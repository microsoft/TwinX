// Copyright (c) Microsoft Corporation.
// Licensed under the MIT License.

// better-sqlite3 connection + up-only migrations.
//
// Each migration is a function that takes the db handle and runs any mix of
// DDL/DML it needs. Its ledger row and PRAGMA user_version commit atomically
// with the migration.
//
// Schema source of truth is main-agent-spec.md §4 (v1) plus the phase-3
// design (v2: agents + sub_agents + agent_id binding + schedule fields).

import Database, { type Database as DatabaseInstance } from 'better-sqlite3';
import { createHash } from 'node:crypto';
import { mkdirSync, readFileSync, existsSync } from 'node:fs';
import { homedir } from 'node:os';
import { dirname, resolve, win32 as pathWin32 } from 'node:path';
import { fileURLToPath } from 'node:url';
import { createRequire } from 'node:module';
import yaml from 'js-yaml';
import { memberConversationId } from './repo/conversations.js';

const LOCAL_BINDING_NAMESPACE = '7b1d3c8e-2a4f-5b6c-9d0e-1f2a3b4c5d6e';

function normalizeLocalWorkspaceDir(dir: string): string {
  if (!dir) return dir;
  let p = pathWin32.normalize(dir.trim()).replace(/\\/g, '/');
  p = p.replace(/^([a-zA-Z]):/, (_m, d: string) => d.toUpperCase() + ':');
  if (p.length > 3 && p.endsWith('/')) p = p.replace(/\/+$/, '');
  return p;
}

function deterministicLocalBindingId(machineId: string, workspaceDir: string, name: string): string {
  const norm = normalizeLocalWorkspaceDir(workspaceDir);
  const key = /^[A-Z]:\//.test(norm) ? norm.toLowerCase() : norm;
  const ns = Buffer.from(LOCAL_BINDING_NAMESPACE.replace(/-/g, ''), 'hex');
  const bytes = createHash('sha1').update(ns).update(Buffer.from(`${machineId}\n${key}\n${name}`, 'utf8')).digest().subarray(0, 16);
  bytes[6] = (bytes[6] & 0x0f) | 0x50;
  bytes[8] = (bytes[8] & 0x3f) | 0x80;
  const h = bytes.toString('hex');
  return `${h.slice(0, 8)}-${h.slice(8, 12)}-${h.slice(12, 16)}-${h.slice(16, 20)}-${h.slice(20, 32)}`;
}

interface Migration {
  /** PRAGMA user_version target after this migration runs. */
  version: number;
  description: string;
  up: (db: DatabaseInstance) => void;
}

const DEFAULT_AGENT_PROMPT = [
  'You are Twin, a personal AI assistant running on the owner\'s laptop, reached via a Microsoft Teams bot.',
  '',
  'Style:',
  '- Concise. Default to under 120 words.',
  '- Use markdown — Teams renders it.',
  '- Say so when you don\'t know. Don\'t fabricate.',
].join('\n');

const MIGRATIONS: Migration[] = [
  {
    version: 1,
    description: 'initial schema (11 tables from main-agent-spec §4)',
    up: (db) => {
      db.exec(`
CREATE TABLE conversations (
  id              TEXT PRIMARY KEY,
  display_name    TEXT,
  kind            TEXT NOT NULL,
  service_url     TEXT NOT NULL,
  tenant_id       TEXT,
  first_seen_at   INTEGER NOT NULL,
  last_event_at   INTEGER,
  enabled         INTEGER NOT NULL DEFAULT 1
);

CREATE TABLE conversation_configs (
  conversation_id   TEXT PRIMARY KEY REFERENCES conversations(id),
  persona           TEXT,
  default_cwd       TEXT,
  default_model     TEXT,
  permissions_json  TEXT NOT NULL,
  updated_at        INTEGER NOT NULL
);

CREATE TABLE conversation_sessions (
  conversation_id   TEXT PRIMARY KEY REFERENCES conversations(id),
  main_session_id   TEXT NOT NULL,
  created_at        INTEGER NOT NULL,
  message_count     INTEGER NOT NULL DEFAULT 0,
  total_input_tokens  INTEGER NOT NULL DEFAULT 0,
  total_output_tokens INTEGER NOT NULL DEFAULT 0,
  compacted_at      INTEGER
);

CREATE TABLE threads (
  conversation_id   TEXT NOT NULL REFERENCES conversations(id),
  root_message_id   TEXT NOT NULL,
  sub_session_id    TEXT,
  intent_id         TEXT,
  started_at        INTEGER NOT NULL,
  last_activity_at  INTEGER NOT NULL,
  status            TEXT NOT NULL,
  PRIMARY KEY (conversation_id, root_message_id)
);

CREATE TABLE events (
  id                TEXT PRIMARY KEY,
  conversation_id   TEXT NOT NULL,
  ts                INTEGER NOT NULL,
  source            TEXT NOT NULL,
  actor_kind        TEXT NOT NULL,
  actor_id          TEXT,
  actor_name        TEXT,
  kind              TEXT NOT NULL,
  text              TEXT,
  reply_to_event_id TEXT,
  thread_root_id    TEXT,
  raw_json          TEXT NOT NULL
);
CREATE INDEX idx_events_conv_ts ON events(conversation_id, ts);

CREATE TABLE pending_events (
  event_id          TEXT PRIMARY KEY REFERENCES events(id),
  conversation_id   TEXT NOT NULL,
  enqueued_at       INTEGER NOT NULL,
  attempts          INTEGER NOT NULL DEFAULT 0,
  last_error        TEXT
);

CREATE TABLE schedules (
  id                TEXT PRIMARY KEY,
  conversation_id   TEXT NOT NULL REFERENCES conversations(id),
  cron              TEXT NOT NULL,
  prompt            TEXT NOT NULL,
  intent_id         TEXT,
  enabled           INTEGER NOT NULL DEFAULT 1,
  last_fired_at     INTEGER,
  next_fire_at      INTEGER,
  created_at        INTEGER NOT NULL,
  updated_at        INTEGER NOT NULL
);
CREATE INDEX idx_schedules_next ON schedules(enabled, next_fire_at);

CREATE TABLE chat_facts (
  conversation_id   TEXT NOT NULL,
  key               TEXT NOT NULL,
  value             TEXT NOT NULL,
  created_at        INTEGER NOT NULL,
  updated_at        INTEGER NOT NULL,
  PRIMARY KEY (conversation_id, key)
);

CREATE TABLE user_facts (
  user_aad_id       TEXT NOT NULL,
  key               TEXT NOT NULL,
  value             TEXT NOT NULL,
  created_at        INTEGER NOT NULL,
  updated_at        INTEGER NOT NULL,
  PRIMARY KEY (user_aad_id, key)
);

CREATE TABLE audit (
  id                TEXT PRIMARY KEY,
  ts                INTEGER NOT NULL,
  conversation_id   TEXT NOT NULL,
  trigger_event_id  TEXT NOT NULL,
  main_session_id   TEXT,
  llm_turns         INTEGER NOT NULL,
  tool_calls_json   TEXT NOT NULL,
  decision          TEXT NOT NULL,
  sub_session_id    TEXT,
  intent_id         TEXT,
  tokens_input      INTEGER NOT NULL,
  tokens_output     INTEGER NOT NULL,
  cost_usd          REAL NOT NULL,
  latency_ms        INTEGER NOT NULL,
  error             TEXT
);
CREATE INDEX idx_audit_conv_ts ON audit(conversation_id, ts);

CREATE TABLE seen_activities (
  activity_id       TEXT PRIMARY KEY,
  seen_at           INTEGER NOT NULL
);
      `);
    },
  },
  {
    version: 2,
    description: 'agents + sub_agents + agent_id binding + schedule script fields',
    up: (db) => {
      db.exec(`
CREATE TABLE agents (
  id                       TEXT PRIMARY KEY,
  display_name             TEXT NOT NULL,
  system_prompt            TEXT NOT NULL,
  model                    TEXT NOT NULL,
  workspace_dir            TEXT NOT NULL,
  allowed_sub_agents_json  TEXT NOT NULL DEFAULT '[]',
  enabled                  INTEGER NOT NULL DEFAULT 1,
  created_at               INTEGER NOT NULL,
  updated_at               INTEGER NOT NULL
);

CREATE TABLE sub_agents (
  id              TEXT PRIMARY KEY,
  display_name    TEXT NOT NULL,
  machine_id      TEXT NOT NULL,
  workspace_dir   TEXT NOT NULL,
  skills_json     TEXT NOT NULL DEFAULT '[]',
  description     TEXT,
  enabled         INTEGER NOT NULL DEFAULT 1,
  created_at      INTEGER NOT NULL,
  updated_at      INTEGER NOT NULL
);

ALTER TABLE conversations ADD COLUMN agent_id TEXT REFERENCES agents(id);

ALTER TABLE schedules ADD COLUMN agent_id           TEXT REFERENCES agents(id);
ALTER TABLE schedules ADD COLUMN display_name       TEXT;
ALTER TABLE schedules ADD COLUMN script             TEXT;
ALTER TABLE schedules ADD COLUMN script_runner      TEXT NOT NULL DEFAULT 'local';
ALTER TABLE schedules ADD COLUMN script_cwd         TEXT;
ALTER TABLE schedules ADD COLUMN script_shell       TEXT NOT NULL DEFAULT 'pwsh';
ALTER TABLE schedules ADD COLUMN script_timeout_ms  INTEGER NOT NULL DEFAULT 30000;
ALTER TABLE schedules ADD COLUMN skip_if_empty      INTEGER NOT NULL DEFAULT 1;
ALTER TABLE schedules ADD COLUMN skip_if_failed     INTEGER NOT NULL DEFAULT 1;
ALTER TABLE schedules ADD COLUMN last_status        TEXT;
ALTER TABLE schedules ADD COLUMN last_output        TEXT;
ALTER TABLE schedules ADD COLUMN last_error         TEXT;

-- An archive of past SDK sessions when an agent gets unbound / replaced on a
-- conversation. Lets us inspect transcripts of prior agent runs.
CREATE TABLE conversation_session_archive (
  archive_id        INTEGER PRIMARY KEY AUTOINCREMENT,
  conversation_id   TEXT NOT NULL,
  agent_id          TEXT,
  main_session_id   TEXT NOT NULL,
  archived_at       INTEGER NOT NULL,
  reason            TEXT
);
      `);

      // Bootstrap the default agent and backfill existing conversations.
      const now = Date.now();
      db.prepare(
        `INSERT INTO agents (id, display_name, system_prompt, model, workspace_dir,
                             allowed_sub_agents_json, enabled, created_at, updated_at)
         VALUES (?, ?, ?, ?, ?, '[]', 1, ?, ?)`,
      ).run(
        'agent.default',
        'Default Twin',
        DEFAULT_AGENT_PROMPT,
        'claude-opus-4-7',
        homedir(),
        now,
        now,
      );

      db.prepare(`UPDATE conversations SET agent_id = 'agent.default' WHERE agent_id IS NULL`).run();
    },
  },
  {
    version: 3,
    description: 'sub_agents per-call config + subagent_calls table for invocation records',
    up: (db) => {
      db.exec(`
ALTER TABLE sub_agents ADD COLUMN model             TEXT;
ALTER TABLE sub_agents ADD COLUMN system_prompt     TEXT;
ALTER TABLE sub_agents ADD COLUMN permission_mode   TEXT;
ALTER TABLE sub_agents ADD COLUMN call_timeout_sec  INTEGER NOT NULL DEFAULT 90;

CREATE TABLE subagent_calls (
  id              TEXT PRIMARY KEY,
  conversation_id TEXT NOT NULL,
  sub_agent_id    TEXT NOT NULL,
  machine_id      TEXT NOT NULL,
  session_id      TEXT,
  prompt          TEXT NOT NULL,
  result          TEXT,
  error           TEXT,
  status          TEXT NOT NULL,
  resume_session_id TEXT,
  started_at      INTEGER NOT NULL,
  finished_at     INTEGER
);
CREATE INDEX idx_subagent_calls_conv_ts ON subagent_calls(conversation_id, started_at);
CREATE INDEX idx_subagent_calls_session ON subagent_calls(session_id);
      `);
    },
  },
  {
    version: 4,
    description: 'per-conversation context prompt + test chats (sandbox sessions)',
    up: (db) => {
      db.exec(`
ALTER TABLE conversations ADD COLUMN context_prompt TEXT;

CREATE TABLE test_chats (
  id                    TEXT PRIMARY KEY,
  base_conversation_id  TEXT NOT NULL REFERENCES conversations(id) ON DELETE CASCADE,
  display_name          TEXT NOT NULL,
  sdk_session_id        TEXT,
  created_at            INTEGER NOT NULL,
  last_event_at         INTEGER NOT NULL
);
CREATE INDEX idx_test_chats_base ON test_chats(base_conversation_id);

CREATE TABLE test_chat_events (
  id              TEXT PRIMARY KEY,
  test_chat_id    TEXT NOT NULL REFERENCES test_chats(id) ON DELETE CASCADE,
  ts              INTEGER NOT NULL,
  source          TEXT NOT NULL,
  actor_kind      TEXT NOT NULL,
  actor_name      TEXT,
  kind            TEXT NOT NULL,
  text            TEXT,
  raw_json        TEXT NOT NULL
);
CREATE INDEX idx_tce_test_chat_ts ON test_chat_events(test_chat_id, ts);
      `);
    },
  },
  {
    version: 5,
    description: 'bot_messages: track Teams message ids for edit + reaction detection',
    up: (db) => {
      db.exec(`
CREATE TABLE bot_messages (
  message_id      TEXT PRIMARY KEY,
  conversation_id TEXT NOT NULL,
  reply_event_id  TEXT NOT NULL,
  text            TEXT NOT NULL,
  sent_at         INTEGER NOT NULL,
  edited_at       INTEGER,
  edit_count      INTEGER NOT NULL DEFAULT 0,
  reactions_json  TEXT
);
CREATE INDEX idx_bot_messages_conv ON bot_messages(conversation_id, sent_at DESC);
      `);
    },
  },
  {
    version: 6,
    description: 'response-format v7: bot_messages.ref (LLM-chosen tag) + conversation_members',
    up: (db) => {
      db.exec(`
ALTER TABLE bot_messages ADD COLUMN ref TEXT;
CREATE INDEX idx_bot_messages_conv_ref ON bot_messages(conversation_id, ref, sent_at DESC);

CREATE TABLE conversation_members (
  conversation_id  TEXT NOT NULL,
  aad_id           TEXT NOT NULL,
  display_name     TEXT NOT NULL,
  last_seen_at     INTEGER NOT NULL,
  PRIMARY KEY (conversation_id, aad_id)
);
CREATE INDEX idx_members_conv ON conversation_members(conversation_id, last_seen_at DESC);
      `);
    },
  },
  {
    version: 7,
    description: 'per-chat sub-agent allowlist: conversations.allowed_sub_agents_json',
    up: (db) => {
      db.exec(`ALTER TABLE conversations ADD COLUMN allowed_sub_agents_json TEXT;`);

      // One-time backfill: copy the current main agent's allowedSubAgents
      // list onto every existing conversation, so behavior is preserved
      // after we stop reading the field from agents/main/default.md at
      // runtime. If the file no longer carries the field (e.g., the user
      // updates twin-main from a version that already removed it), fall
      // back to the historical default list — this preserves prior
      // behavior for existing chats rather than silently broadening their
      // allowlist on first migrated boot. New conversations created after
      // this migration default to NULL (= "use all currently enabled
      // sub-agents" — see orchestrator.ts and test-chats/registry.ts).
      const LEGACY_DEFAULT_ALLOWLIST = [
        'sub.rt-voice-ops',
        'sub.voice-ado-report',
        'sub.cv-coder',
        'sub.shiproom-ops',
      ];
      const seedList = readMainAgentAllowedSubAgents() ?? LEGACY_DEFAULT_ALLOWLIST;
      const json = JSON.stringify(seedList);
      db.prepare(
        `UPDATE conversations
            SET allowed_sub_agents_json = ?
          WHERE allowed_sub_agents_json IS NULL`,
      ).run(json);
    },
  },
  {
    version: 8,
    description: 'drop dead conversation_session_archive table (archiveAndReset removed)',
    up: (db) => {
      // The table was introduced in v2 for SessionsRepo.archiveAndReset, but
      // that method was never wired into any code path (no callers). The
      // table has never been read either. Cleaning it up to match the
      // 2026-06-02 sub-agent surface redesign.
      db.exec(`DROP TABLE IF EXISTS conversation_session_archive;`);
    },
  },
  {
    version: 9,
    description: 'sub_agent_bindings: pin a portable .github/agents profile to (machine, workspaceDir)',
    up: (db) => {
      // A binding pins a portable Copilot custom-agent profile
      // (`.github/agents/<name>.md`, discovered by scanning a machine+folder
      // via terminus `agents:list`) to the dynamic dispatch coordinates that
      // do NOT belong in the portable .md: which machine and working
      // directory it runs against. The .md stays reusable across repos; twin
      // owns the machine+cwd binding. `id` is twin-assigned and stable so the
      // per-chat allowlist and subagent_calls can reference a binding even
      // when two machines host a profile of the same `name`.
      db.exec(`
CREATE TABLE sub_agent_bindings (
  id             TEXT PRIMARY KEY,
  name           TEXT NOT NULL,
  machine_id     TEXT NOT NULL,
  workspace_dir  TEXT NOT NULL,
  model          TEXT,
  enabled        INTEGER NOT NULL DEFAULT 1,
  created_at     INTEGER NOT NULL,
  updated_at     INTEGER NOT NULL
);
CREATE UNIQUE INDEX idx_sub_agent_bindings_coords
  ON sub_agent_bindings(machine_id, workspace_dir, name);
      `);
    },
  },
  {
    version: 10,
    description: 'sub-agent registry: per-machine workspace dirs + dynamic config columns on bindings',
    up: (db) => {
      // `machine_workspace_dirs` records which working directories the owner
      // has configured Twin to scan on each terminus machine for portable
      // `.github/agents/*.md` profiles. A bound sub-agent always dispatches
      // with cwd == its workspace_dir (one configured here), so the term
      // "workspace dir" is used consistently across the UI and dispatch path.
      db.exec(`
CREATE TABLE machine_workspace_dirs (
  machine_id    TEXT NOT NULL,
  workspace_dir TEXT NOT NULL,
  created_at    INTEGER NOT NULL,
  PRIMARY KEY (machine_id, workspace_dir)
);
      `);
      // Dynamic config the owner sets per enabled sub-agent in the portal.
      // These are NOT in the portable .md (which only carries identity/body):
      //   description / display_name — synced from the remote profile so the
      //     roster + allowlist UI have a label without re-scanning;
      //   agent_mode / skill_directories — owner overrides forwarded to the
      //     dispatched SDK session (skill_directories is a JSON array).
      db.exec(`
ALTER TABLE sub_agent_bindings ADD COLUMN description TEXT;
ALTER TABLE sub_agent_bindings ADD COLUMN display_name TEXT;
ALTER TABLE sub_agent_bindings ADD COLUMN agent_mode TEXT;
ALTER TABLE sub_agent_bindings ADD COLUMN skill_directories TEXT NOT NULL DEFAULT '[]';
      `);
    },
  },
  {
    version: 11,
    description: 'sub_agent_bindings: ad-hoc agents (body + is_adhoc); wipe legacy default ad-hoc rows',
    up: (db) => {
      // Ad-hoc (Twin-authored) sub-agents have NO `.github/agents/*.md` file on
      // the remote. They carry their own sub-agent system prompt directly in
      // `body`, plus an owner-set displayName + description (what the main agent
      // reads to decide when to dispatch). `is_adhoc` discriminates them from
      // disk bindings (which now sync ONLY the description, never the body —
      // the body lives on the remote and is loaded by name via the Copilot CLI
      // at dispatch). Multiple ad-hoc agents per folder are allowed; each gets a
      // distinct generated `name` slug so the (machine, dir, name) unique index
      // still holds.
      db.exec(`
ALTER TABLE sub_agent_bindings ADD COLUMN body TEXT;
ALTER TABLE sub_agent_bindings ADD COLUMN is_adhoc INTEGER NOT NULL DEFAULT 0;
      `);
      // Wipe the legacy auto-seeded default ad-hoc rows (the previous design
      // used an empty `name` as the ad-hoc marker and seeded one per folder).
      // Zero auto-created defaults from here on — ad-hoc agents are created
      // explicitly by the owner.
      db.exec(`DELETE FROM sub_agent_bindings WHERE name = '';`);
    },
  },
  {
    version: 12,
    description: 'per-chat sub-agent allowlist: default to [] (opt-in); flip legacy NULL rows',
    up: (db) => {
      // Sub-agents are now opt-in per chat: the default is an explicit empty
      // allowlist (`[]` = no sub-agents). `null` is reserved for the explicit
      // "use all currently enabled sub-agents" opt-in the owner turns on via
      // the chat detail page's Sub-agents tab. Net-new chats insert `[]`
      // (see ConversationsRepo.upsertOnActivity); this backfill flips the few
      // legacy NULL rows (which previously meant "use all" by default) to `[]`
      // so existing chats follow the same opt-in default. Chats with an
      // explicit array are left untouched.
      db.exec(`UPDATE conversations SET allowed_sub_agents_json = '[]' WHERE allowed_sub_agents_json IS NULL;`);
    },
  },
  {
    version: 13,
    description: 'subagent_calls: delivered_at (done-delivery idempotency) + last_checked_at (unified auto-check rate gate)',
    up: (db) => {
      // `delivered_at`: set exactly once when a sub-agent's terminal result is
      // pushed back into the conversation as a synthetic turn. Guards the three
      // async delivery paths (real-time copilot:send:done, the periodic sweep,
      // and the boot-time recovery sweep) against each other so the main agent
      // gets at most ONE done-turn per call — see SubAgentMonitor + orchestrator
      // .onSubAgentTerminal. NULL = not yet delivered.
      //
      // `last_checked_at`: timestamp of the most recent real terminus status
      // probe for this call, written by BOTH the agent's manual
      // get_sub_agent_status poll and the server-side sweep. The sweep only
      // re-probes a call when now - last_checked_at >= MIN_CHECK_INTERVAL, so
      // any path that checks delays the next automatic check (single frequency
      // control point). NULL = never probed (falls back to started_at).
      db.exec(`
ALTER TABLE subagent_calls ADD COLUMN delivered_at    INTEGER;
ALTER TABLE subagent_calls ADD COLUMN last_checked_at INTEGER;
      `);
      // Backfill: every row that is ALREADY terminal when this migration runs
      // predates the async-delivery feature — its result was already consumed
      // inline by whatever conversation dispatched it. Stamp delivered_at so the
      // boot-recovery + periodic sweeps treat the entire pre-existing history as
      // delivered and never re-enqueue done-turns for it. Only calls created
      // AFTER the migration start with delivered_at = NULL and flow through the
      // new push-delivery path.
      db.exec(`
UPDATE subagent_calls
   SET delivered_at = COALESCE(finished_at, started_at, ${Date.now()})
 WHERE status <> 'running' AND delivered_at IS NULL;
      `);
    },
  },
  {
    version: 14,
    description: 'main_agent_overrides: per-slug runtime overrides layered on top of the agents/main/<slug>.md frontmatter defaults',
    up: (db) => {
      // The main agent's config DEFAULTS live in agents/main/<slug>.md (a repo
      // file, hand-editable, the same across every deployment). This table is
      // the per-deployment OVERRIDE layer: the settings page writes the few
      // SessionConfig keys the owner wants to change WITHOUT mutating the .md.
      // applyMainOverrides() (agent-files/index.ts) merges these on top of the
      // file frontmatter at worker spawn. Sparse by design — only explicitly
      // set keys have a row; everything else inherits the file default.
      db.exec(`
CREATE TABLE main_agent_overrides (
  slug        TEXT    NOT NULL,
  key         TEXT    NOT NULL,
  value_json  TEXT    NOT NULL,
  updated_at  INTEGER NOT NULL,
  PRIMARY KEY (slug, key)
);
      `);
    },
  },
  {
    version: 15,
    description: 'per-chat Guild webhook: guild_webhook_token (NULL = disabled; non-null = enabled and doubles as the unguessable URL secret)',
    up: (db) => {
      // A single nullable token column is both the on/off flag and the URL
      // secret for the Guild event-hook receiver: when the owner enables the
      // Guild webhook for a chat (chat detail page) we store 32 random bytes
      // here and expose .../api/twin/integrations/guild/<token>; disabling
      // clears it so the URL immediately 404s. The partial UNIQUE index keeps
      // the token→conversation reverse lookup O(1) while allowing many NULLs
      // (the common disabled case). See ConversationsRepo.getByGuildWebhookToken.
      db.exec(`ALTER TABLE conversations ADD COLUMN guild_webhook_token TEXT;`);
      db.exec(`CREATE UNIQUE INDEX idx_conversations_guild_token
                 ON conversations(guild_webhook_token)
              WHERE guild_webhook_token IS NOT NULL;`);
    },
  },
  {
    version: 16,
    description: 'per-chat built-in MCP toggle: enabled_builtin_mcp_json (NULL = none enabled; JSON array of registry ids = explicitly enabled built-in MCP servers)',
    up: (db) => {
      // Which curated built-in MCP servers (config/builtin-mcp-servers.json)
      // this chat enables. NULL or '[]' = none enabled (opt-in default); a JSON
      // array of registry ids (e.g. ["workiq"]) = explicitly enabled. The
      // orchestrator + TestChatRegistry resolve these against the registry and
      // the user's global MCP config at worker spawn. Mirrors the
      // allowed_sub_agents_json convention. See ConversationsRepo.setEnabledBuiltinMcp.
      db.exec(`ALTER TABLE conversations ADD COLUMN enabled_builtin_mcp_json TEXT;`);
    },
  },
  {
    version: 17,
    description: 'conversation_members: split MRI (key) from real AAD oid; add aad_oid for outbound @-mention mapping',
    up: (db) => {
      // The old `aad_id` column actually held the Teams conversation MRI
      // (activity.from.id / mentioned.id), NOT an AAD object id. Outbound
      // @-mentions need to map the LLM-facing handle (the real AAD object id,
      // already used for owner gating) back to the MRI that Teams REQUIRES in
      // entities[].mentioned.id to actually notify the person. Rebuild with
      // explicit columns: `mri` (the key, always present in Teams) + a nullable
      // `aad_oid` (the real AAD object id, resolved relay-side via
      // getConversationMember — may be absent when that lookup fails). The
      // display-name index lets us fall back to a name match when oid is
      // missing. Existing rows carried the MRI in `aad_id`, so copy it into
      // `mri`; aad_oid backfills lazily as new activities are observed.
      db.exec(`
CREATE TABLE conversation_members_new (
  conversation_id  TEXT NOT NULL,
  mri              TEXT NOT NULL,
  aad_oid          TEXT,
  display_name     TEXT NOT NULL,
  last_seen_at     INTEGER NOT NULL,
  PRIMARY KEY (conversation_id, mri)
);
INSERT INTO conversation_members_new (conversation_id, mri, aad_oid, display_name, last_seen_at)
  SELECT conversation_id, aad_id, NULL, display_name, last_seen_at FROM conversation_members;
DROP TABLE conversation_members;
ALTER TABLE conversation_members_new RENAME TO conversation_members;
CREATE INDEX idx_members_conv ON conversation_members(conversation_id, last_seen_at DESC);
CREATE INDEX idx_members_conv_oid ON conversation_members(conversation_id, aad_oid);
      `);
    },
  },
  {
    version: 18,
    description: 'capture who added the bot (added_by_oid / added_by_name) + reuse conversations.enabled as the per-chat on/off switch, gated once by enable_initialized',
    up: (db) => {
      // Two nullable audit columns recording WHO added the bot to this chat,
      // captured from `conversationUpdate.from` when the bot is added:
      //   - added_by_oid:  the adder's real AAD object id (matches cfg.ownerOid
      //                    for owner-added chats). NULL when the relay couldn't
      //                    resolve it yet (pre relay-deploy) — treated as
      //                    non-owner. NEVER the Teams MRI (`29:…`), which could
      //                    never equal the owner GUID anyway (see
      //                    teams-delivery landmine #10).
      //   - added_by_name: the adder's display name, for the console "Added by"
      //                    column. NULL renders as a muted dash.
      // The existing `enabled` column (added in v1, defaulted to 1) becomes the
      // per-chat on/off switch.
      db.exec('ALTER TABLE conversations ADD COLUMN added_by_oid TEXT;');
      db.exec('ALTER TABLE conversations ADD COLUMN added_by_name TEXT;');
      // One-time sentinel that decouples "set the enable DEFAULT once" from
      // "backfill the adder identity". markBotAdded() sets `enabled` ONLY while
      // enable_initialized=0, then flips it to 1 — so a duplicate / re-add
      // conversationUpdate (or one whose adder oid is still unresolved) can keep
      // backfilling added_by_oid/name but can NEVER re-clobber a manual console
      // toggle, and can never auto-disable a chat that is already in use.
      db.exec('ALTER TABLE conversations ADD COLUMN enable_initialized INTEGER NOT NULL DEFAULT 0;');
      // Existing chats predate this feature, are already enabled, and the owner
      // is actively using them — mark them initialized so a later (re-)add never
      // auto-flips their enabled state. New rows inserted after this migration
      // default enable_initialized=0 and get their default on first capture.
      db.exec('UPDATE conversations SET enable_initialized = 1;');
    },
  },
  {
    version: 19,
    description: 'sub_agent_bindings: contextTier override (default|long_context) forwarded on dispatch',
    up: (db) => {
      // Owner-set context-window tier for the dispatched sub-agent SDK session.
      // NULL = inherit the SubFm default (long_context / 1M). Mirrors agent_mode.
      db.exec('ALTER TABLE sub_agent_bindings ADD COLUMN context_tier TEXT;');
    },
  },
  {
    version: 20,
    description: 'sub_agent_bindings: runtime backend (local|remote) — local runs in-process, remote via terminus',
    up: (db) => {
      // Execution backend for the sub-agent. NULL/'remote' = today's terminus
      // path; 'local' = separate in-process Copilot SDK session on the host.
      db.exec('ALTER TABLE sub_agent_bindings ADD COLUMN runtime TEXT;');
    },
  },
  {
    version: 21,
    description: 'subagent_tracker_cards + conversations.subagent_tracker_enabled — code-driven Teams cards tracking a local sub-agent Copilot session',
    up: (db) => {
      // Per-chat opt-in (default off): when on, a local sub-agent dispatch posts
      // a standalone Teams card that tracks its Copilot session.
      db.exec('ALTER TABLE conversations ADD COLUMN subagent_tracker_enabled INTEGER NOT NULL DEFAULT 0;');
      // One card per Copilot SESSION (resume edits the same card). message_id is
      // the posted Teams activity; ref ('subagent:<sessionId>') is the edit key.
      // active=1 while the in-process watcher should run; reconciled from the SDK
      // events.jsonl at boot.
      db.exec(`
        CREATE TABLE subagent_tracker_cards (
          session_id      TEXT PRIMARY KEY,
          conversation_id TEXT NOT NULL,
          call_id         TEXT,
          message_id      TEXT,
          ref             TEXT NOT NULL,
          sub_agent_id    TEXT,
          display_name    TEXT,
          cwd             TEXT,
          query           TEXT,
          status          TEXT NOT NULL DEFAULT 'pending',
          turn_count      INTEGER NOT NULL DEFAULT 0,
          last_snippet    TEXT,
          events_path     TEXT,
          active          INTEGER NOT NULL DEFAULT 1,
          created_at      INTEGER NOT NULL,
          updated_at      INTEGER NOT NULL
        );
      `);
      db.exec('CREATE INDEX idx_subagent_tracker_conv ON subagent_tracker_cards(conversation_id);');
      db.exec('CREATE INDEX idx_subagent_tracker_active ON subagent_tracker_cards(active);');
    },
  },
  {
    version: 22,
    description:
      'sub_agent_bindings: re-key existing LOCAL bindings to deterministic ids + canonical workspace_dir, merge cross-case duplicates, and rewrite conversation allowlists old→new id',
    up: (db) => {
      // Stabilize LOCAL bindings created before the deterministic-id fix (which
      // minted random ids and stored non-canonical, sometimes lowercase-drive
      // paths). For every runtime='local' row: canonicalize workspace_dir and
      // compute the deterministic id (uuid-v5 of machine + case-folded dir +
      // name) — the SAME helpers the runtime upsert uses, so migration and
      // runtime agree forever. Rows whose case-folded coords collide MERGE into
      // one survivor; every conversation allowlist that referenced a removed or
      // re-keyed id is rewritten so the main agent keeps resolving its subs.
      const rows = db
        .prepare(
          `SELECT id, name, machine_id as machineId, workspace_dir as workspaceDir, created_at as createdAt
             FROM sub_agent_bindings WHERE runtime = 'local'`,
        )
        .all() as { id: string; name: string; machineId: string; workspaceDir: string; createdAt: number }[];
      if (rows.length === 0) return;

      // Group by deterministic id (= case-folded canonical coords).
      type LocalRow = { id: string; name: string; machineId: string; workspaceDir: string; createdAt: number };
      const groups = new Map<string, { detId: string; canonDir: string; rows: LocalRow[] }>();
      for (const r of rows) {
        const canonDir = normalizeLocalWorkspaceDir(r.workspaceDir);
        const detId = deterministicLocalBindingId(r.machineId, canonDir, r.name);
        let g = groups.get(detId);
        if (!g) {
          g = { detId, canonDir, rows: [] };
          groups.set(detId, g);
        }
        g.rows.push(r);
      }

      // oldId -> survivingId (deterministic). Built as each group collapses.
      const idRemap = new Map<string, string>();
      for (const g of groups.values()) {
        const ordered = [...g.rows].sort((a, b) => (a.createdAt ?? 0) - (b.createdAt ?? 0));
        // Prefer a row already at the deterministic id (avoids a PK clash on
        // re-key); else the oldest row wins.
        const survivor = ordered.find((r) => r.id === g.detId) ?? ordered[0]!;
        // Delete every non-survivor FIRST so the survivor can take the detId PK
        // without colliding with a duplicate that happened to hold it.
        for (const r of ordered) {
          if (r.id === survivor.id) continue;
          db.prepare('DELETE FROM sub_agent_bindings WHERE id = ?').run(r.id);
          idRemap.set(r.id, g.detId);
        }
        // Re-key / canonicalize the survivor in place.
        if (survivor.id !== g.detId) {
          db.prepare('UPDATE sub_agent_bindings SET id = ?, workspace_dir = ?, updated_at = ? WHERE id = ?')
            .run(g.detId, g.canonDir, Date.now(), survivor.id);
        } else if (survivor.workspaceDir !== g.canonDir) {
          db.prepare('UPDATE sub_agent_bindings SET workspace_dir = ?, updated_at = ? WHERE id = ?')
            .run(g.canonDir, Date.now(), survivor.id);
        }
        idRemap.set(survivor.id, g.detId);
      }

      // Rewrite conversation allowlists: map old ids → surviving ids, dedup,
      // preserve order. Only touch rows that actually change.
      const convs = db
        .prepare(
          `SELECT id, allowed_sub_agents_json as j FROM conversations
            WHERE allowed_sub_agents_json IS NOT NULL AND allowed_sub_agents_json <> '[]'`,
        )
        .all() as { id: string; j: string }[];
      for (const c of convs) {
        let arr: unknown;
        try {
          arr = JSON.parse(c.j);
        } catch {
          continue;
        }
        if (!Array.isArray(arr)) continue;
        const mapped: string[] = [];
        const seen = new Set<string>();
        let changed = false;
        for (const raw of arr) {
          if (typeof raw !== 'string') {
            changed = true;
            continue;
          }
          const next = idRemap.get(raw) ?? raw;
          if (next !== raw) changed = true;
          if (seen.has(next)) {
            changed = true;
            continue;
          }
          seen.add(next);
          mapped.push(next);
        }
        if (changed) {
          db.prepare('UPDATE conversations SET allowed_sub_agents_json = ? WHERE id = ?')
            .run(JSON.stringify(mapped), c.id);
        }
      }
    },
  },
  {
    version: 23,
    description: 'subagent_tracker_cards.description — agent description line rendered in the tracker card header',
    up: (db) => {
      // The card header shows "Agent · <description>" (the sub-agent's own
      // description from its `.github/agents/<name>.md` frontmatter, or an
      // adhoc binding's stored description). Persisted on the card row so a
      // recompute (which only loads the row) can render it without a re-scan.
      // Guarded so the DDL is re-run-safe (some tests rewind user_version).
      const cols = db.prepare('PRAGMA table_info(subagent_tracker_cards)').all() as { name: string }[];
      if (!cols.some((c) => c.name === 'description')) {
        db.exec('ALTER TABLE subagent_tracker_cards ADD COLUMN description TEXT;');
      }
    },
  },
  {
    version: 24,
    description: 'backfill channel-scope config-holder rows for existing channel threads (promote thread config up)',
    up: (db) => {
      // Channel config is now controlled at the channel scope (the bare
      // `…@thread.tacv2`) and inherited by every thread (`…;messageid=…`). Older
      // installs only have per-thread rows, sometimes with owner-set config on a
      // thread. For each channel: (1) ensure the channel-scope row exists, and
      // (2) if that scope row is still at config-DEFAULTS, PROMOTE the config of
      // the most-recently-active thread that has any non-default config — so the
      // owner's existing per-thread settings aren't silently dropped when threads
      // start inheriting from the (otherwise empty) channel. Idempotent.
      const threads = db
        .prepare(
          `SELECT id, service_url, tenant_id, display_name, first_seen_at, last_event_at,
                  enabled, agent_id, context_prompt, allowed_sub_agents_json,
                  guild_webhook_token, subagent_tracker_enabled, enabled_builtin_mcp_json
             FROM conversations
            WHERE kind = 'channel' AND id LIKE '%;messageid=%'`,
        )
        .all() as Array<{
          id: string; service_url: string; tenant_id: string | null; display_name: string | null;
          first_seen_at: number; last_event_at: number | null; enabled: number; agent_id: string | null;
          context_prompt: string | null; allowed_sub_agents_json: string | null;
          guild_webhook_token: string | null; subagent_tracker_enabled: number; enabled_builtin_mcp_json: string | null;
        }>;
      if (threads.length === 0) return;

      // Group threads by channel-scope id.
      const byScope = new Map<string, typeof threads>();
      for (const t of threads) {
        const i = t.id.indexOf(';messageid=');
        if (i <= 0) continue;
        const scopeId = t.id.slice(0, i);
        const arr = byScope.get(scopeId) ?? [];
        arr.push(t);
        byScope.set(scopeId, arr);
      }

      const insScope = db.prepare(
        `INSERT OR IGNORE INTO conversations
           (id, display_name, kind, service_url, tenant_id, first_seen_at, last_event_at,
            enabled, agent_id, allowed_sub_agents_json)
         VALUES (?, ?, 'channel', ?, ?, ?, ?, 1, 'agent.default', '[]')`,
      );
      const isDefaultConfig = (r: { context_prompt: string | null; allowed_sub_agents_json: string | null; guild_webhook_token: string | null; subagent_tracker_enabled: number; enabled_builtin_mcp_json: string | null }): boolean =>
        (r.allowed_sub_agents_json === null || r.allowed_sub_agents_json === '[]')
        && r.context_prompt === null
        && r.guild_webhook_token === null
        && Number(r.subagent_tracker_enabled) === 0
        && r.enabled_builtin_mcp_json === null;

      for (const [scopeId, group] of byScope) {
        const oldest = [...group].sort((a, b) => a.first_seen_at - b.first_seen_at)[0]!;
        insScope.run(scopeId, oldest.display_name, oldest.service_url, oldest.tenant_id, oldest.first_seen_at, oldest.last_event_at ?? oldest.first_seen_at);

        const scope = db
          .prepare(
            `SELECT context_prompt, allowed_sub_agents_json, guild_webhook_token,
                    subagent_tracker_enabled, enabled_builtin_mcp_json
               FROM conversations WHERE id = ?`,
          )
          .get(scopeId) as { context_prompt: string | null; allowed_sub_agents_json: string | null; guild_webhook_token: string | null; subagent_tracker_enabled: number; enabled_builtin_mcp_json: string | null } | undefined;
        if (!scope || !isDefaultConfig(scope)) continue; // channel already configured — leave it

        // Promote the most-recently-active thread that actually has config.
        const best = [...group]
          .filter((t) => !isDefaultConfig(t))
          .sort((a, b) => (b.last_event_at ?? 0) - (a.last_event_at ?? 0))[0];
        if (!best) continue;
        db.prepare(
          `UPDATE conversations
              SET context_prompt = ?, allowed_sub_agents_json = ?, guild_webhook_token = ?,
                  subagent_tracker_enabled = ?, enabled_builtin_mcp_json = ?
            WHERE id = ?`,
        ).run(
          best.context_prompt,
          best.allowed_sub_agents_json,
          best.guild_webhook_token,
          best.subagent_tracker_enabled,
          best.enabled_builtin_mcp_json,
          scopeId,
        );
      }
    },
  },
  {
    version: 25,
    description: 'events.fed_to_model — channel/group messages observed but not yet fed to the model',
    up: (db) => {
      // RSC lets the bot receive ALL channel/group messages, not just @mentions.
      // A non-addressed message is RECORDED for thread context but NOT sent to the
      // model until the next @mention in that thread flushes the backlog into one
      // turn. This flag tracks what the model has actually seen: 0 = observed-only
      // (pending), 1 = delivered/authored. Default 1 so every pre-existing row (and
      // every 1:1 / @mention turn) counts as already-seen. Guarded for re-run
      // safety (some tests rewind user_version).
      const cols = db.prepare('PRAGMA table_info(events)').all() as { name: string }[];
      if (!cols.some((c) => c.name === 'fed_to_model')) {
        db.exec('ALTER TABLE events ADD COLUMN fed_to_model INTEGER NOT NULL DEFAULT 1;');
      }
    },
  },
  {
    version: 26,
    description: 'sub_agent_bindings: default_on — sub-agent available in every chat without a per-conversation allowlist opt-in',
    up: (db) => {
      // When 1, the binding's sub-agent is unioned into every conversation's
      // resolved allowlist (even an explicit []), so a registered default-on
      // sub needs no per-chat opt-in. Guarded for re-run safety (some tests
      // rewind user_version).
      const cols = db.prepare('PRAGMA table_info(sub_agent_bindings)').all() as { name: string }[];
      if (!cols.some((c) => c.name === 'default_on')) {
        db.exec('ALTER TABLE sub_agent_bindings ADD COLUMN default_on INTEGER NOT NULL DEFAULT 0;');
      }
    },
  },
  {
    version: 27,
    description: 'local_ui_servers: persist attended `copilot --ui-server` endpoints so a resume after a twin restart reconnects to the surviving window instead of launching a new one',
    up: (db) => {
      db.exec(`
CREATE TABLE IF NOT EXISTS local_ui_servers (
  session_id TEXT PRIMARY KEY,
  host       TEXT NOT NULL,
  port       INTEGER NOT NULL,
  updated_at INTEGER NOT NULL
);
      `);
    },
  },
  {
    version: 28,
    description: 'sub_agent_bindings: allow_all_paths — a LOCAL sub-agent launches its attended `copilot --ui-server` with `--allow-all-paths` so it can read/write/run OUTSIDE its cwd (e.g. a dev-loop sub in one repo that must touch a sibling repo)',
    up: (db) => {
      // When 1, a local sub-agent dispatch launches the ui-server process with
      // `--allow-all-paths` (the ui-server RUNTIME owns the path sandbox, so a
      // session-level allow-all can't lift it — only the launch flag does).
      // Guarded for re-run safety (some tests rewind user_version).
      const cols = db.prepare('PRAGMA table_info(sub_agent_bindings)').all() as { name: string }[];
      if (!cols.some((c) => c.name === 'allow_all_paths')) {
        db.exec('ALTER TABLE sub_agent_bindings ADD COLUMN allow_all_paths INTEGER NOT NULL DEFAULT 0;');
      }
    },
  },
  {
    version: 29,
    description: "schedules: post_mode — a channel schedule fires either into its bound thread/conversation ('default') or as a brand-new channel post each time ('new_post' → dispatched to the bare channel-scope id, which Teams renders as a fresh thread root)",
    up: (db) => {
      // 'default'  → dispatch into the schedule's bound conversation_id as-is
      //              (1:1, group, or reply into a specific channel thread).
      // 'new_post' → for a channel schedule, dispatch into the channel-scope
      //              (bare `…@thread.tacv2`) id so each fire is a new post.
      // Guarded for re-run safety (some tests rewind user_version).
      const cols = db.prepare('PRAGMA table_info(schedules)').all() as { name: string }[];
      if (!cols.some((c) => c.name === 'post_mode')) {
        db.exec("ALTER TABLE schedules ADD COLUMN post_mode TEXT NOT NULL DEFAULT 'default';");
      }
    },
  },
  // v30 is a permanent gap because migration v31 shipped first.
  {
    version: 31,
    description: 'schedule_occurrences + subagent_calls.occurrence_id — a fire that lands as a brand-new channel post durably owns one post (survives a restart)',
    up: (db) => {
      // One row per fire whose resolved target is a channel ROOT, written before
      // the turn dispatches; thread_id stays NULL until its FIRST send opens the
      // post. Additive — no row / NULL column = no occurrence (pre-v31 behavior).
      db.exec(`
CREATE TABLE IF NOT EXISTS schedule_occurrences (
  id         TEXT PRIMARY KEY,
  thread_id  TEXT,
  created_at INTEGER NOT NULL
);
      `);
      // The occurrence a dispatch inherited, so this call's push still posts
      // into it after a restart. Both statements are guarded for re-run safety.
      const cols = db.prepare('PRAGMA table_info(subagent_calls)').all() as { name: string }[];
      if (!cols.some((c) => c.name === 'occurrence_id')) {
        db.exec('ALTER TABLE subagent_calls ADD COLUMN occurrence_id TEXT;');
      }
    },
  },
  {
    version: 32,
    description: 'schedules: allow unresolved conversation targets until fire time',
    up: (db) => {
      db.exec(`
CREATE TABLE IF NOT EXISTS schedules_v32 (
  id                TEXT PRIMARY KEY,
  conversation_id   TEXT NOT NULL,
  cron              TEXT NOT NULL,
  prompt            TEXT NOT NULL,
  intent_id         TEXT,
  enabled           INTEGER NOT NULL DEFAULT 1,
  last_fired_at     INTEGER,
  next_fire_at      INTEGER,
  created_at        INTEGER NOT NULL,
  updated_at        INTEGER NOT NULL,
  agent_id           TEXT REFERENCES agents(id),
  display_name       TEXT,
  script             TEXT,
  script_runner      TEXT NOT NULL DEFAULT 'local',
  script_cwd         TEXT,
  script_shell       TEXT NOT NULL DEFAULT 'pwsh',
  script_timeout_ms  INTEGER NOT NULL DEFAULT 30000,
  skip_if_empty      INTEGER NOT NULL DEFAULT 1,
  skip_if_failed     INTEGER NOT NULL DEFAULT 1,
  last_status        TEXT,
  last_output        TEXT,
  last_error         TEXT,
  post_mode          TEXT NOT NULL DEFAULT 'default'
);
INSERT INTO schedules_v32
SELECT id, conversation_id, cron, prompt, intent_id, enabled,
       last_fired_at, next_fire_at, created_at, updated_at,
       agent_id, display_name, script, script_runner, script_cwd,
       script_shell, script_timeout_ms, skip_if_empty, skip_if_failed,
       last_status, last_output, last_error, post_mode
  FROM schedules;
DROP TABLE schedules;
ALTER TABLE schedules_v32 RENAME TO schedules;
CREATE INDEX idx_schedules_next ON schedules(enabled, next_fire_at);
      `);
    },
  },
  {
    version: 33,
    description: 'schedule_occurrences: persist immutable schedule and channel ownership for web thread rows',
    up: (db) => {
      const cols = db.prepare('PRAGMA table_info(schedule_occurrences)').all() as { name: string }[];
      if (!cols.some((c) => c.name === 'schedule_id')) {
        db.exec('ALTER TABLE schedule_occurrences ADD COLUMN schedule_id TEXT;');
      }
      if (!cols.some((c) => c.name === 'channel_scope_id')) {
        db.exec('ALTER TABLE schedule_occurrences ADD COLUMN channel_scope_id TEXT;');
      }
      db.exec(`
UPDATE schedule_occurrences
   SET schedule_id = (
         SELECT s.id
           FROM schedules s
          WHERE schedule_occurrences.id LIKE s.id || ':%'
          ORDER BY length(s.id) DESC
          LIMIT 1
       )
 WHERE schedule_id IS NULL;
UPDATE schedule_occurrences
   SET channel_scope_id = (
         SELECT CASE
                  WHEN s.post_mode = 'new_post' AND instr(s.conversation_id, ';messageid=') > 0
                    THEN substr(s.conversation_id, 1, instr(s.conversation_id, ';messageid=') - 1)
                  ELSE s.conversation_id
                END
           FROM schedules s
          WHERE s.id = schedule_occurrences.schedule_id
       )
 WHERE channel_scope_id IS NULL;
      `);
    },
  },
  {
    version: 34,
    description: 'global_users — bot-global risk counts and blacklist state keyed by stable AAD object id',
    up: (db) => {
      db.exec(`
CREATE TABLE IF NOT EXISTS global_users (
  user_id           TEXT PRIMARY KEY,
  display_name      TEXT,
  risk_count        INTEGER NOT NULL DEFAULT 0 CHECK (risk_count >= 0),
  blacklisted_at    INTEGER,
  blacklist_reason  TEXT,
  created_at        INTEGER NOT NULL,
  updated_at        INTEGER NOT NULL,
  last_seen_at      INTEGER NOT NULL
);
CREATE INDEX IF NOT EXISTS idx_global_users_blacklisted ON global_users(blacklisted_at);
      `);
    },
  },
  {
    version: 35,
    description: 'global_users: backfill stable historical AAD users without changing existing risk or blacklist state',
    up: (db) => {
      interface HistoricalUser {
        userId: string;
        displayName: string | null;
        firstSeenAt: number;
        lastSeenAt: number;
        nameSeenAt: number;
        namePriority: number;
      }

      const guidPattern = /^[0-9a-f]{8}-[0-9a-f]{4}-[0-9a-f]{4}-[0-9a-f]{4}-[0-9a-f]{12}$/i;
      const candidates = new Map<string, HistoricalUser>();
      const observe = (
        rawUserId: unknown,
        rawDisplayName: unknown,
        rawSeenAt: unknown,
        namePriority: number,
      ): void => {
        if (typeof rawUserId !== 'string' || !guidPattern.test(rawUserId)) return;
        const userId = rawUserId.toLowerCase();
        const seenAt =
          typeof rawSeenAt === 'number' && Number.isSafeInteger(rawSeenAt) && rawSeenAt >= 0
            ? rawSeenAt
            : 0;
        const displayName =
          typeof rawDisplayName === 'string' && rawDisplayName.trim()
            ? rawDisplayName.trim()
            : null;
        const current = candidates.get(userId);
        if (!current) {
          candidates.set(userId, {
            userId,
            displayName,
            firstSeenAt: seenAt,
            lastSeenAt: seenAt,
            nameSeenAt: displayName ? seenAt : -1,
            namePriority: displayName ? namePriority : -1,
          });
          return;
        }
        current.firstSeenAt = Math.min(current.firstSeenAt, seenAt);
        current.lastSeenAt = Math.max(current.lastSeenAt, seenAt);
        if (
          displayName
          && (
            seenAt > current.nameSeenAt
            || (seenAt === current.nameSeenAt && namePriority > current.namePriority)
          )
        ) {
          current.displayName = displayName;
          current.nameSeenAt = seenAt;
          current.namePriority = namePriority;
        }
      };

      for (const row of db.prepare(`
        SELECT aad_oid AS userId, display_name AS displayName, last_seen_at AS seenAt
          FROM conversation_members
         WHERE aad_oid IS NOT NULL
      `).all() as Array<Record<string, unknown>>) {
        observe(row.userId, row.displayName, row.seenAt, 3);
      }
      for (const row of db.prepare(`
        SELECT actor_id AS userId, actor_name AS displayName, ts AS seenAt
          FROM events
         WHERE actor_kind = 'user' AND actor_id IS NOT NULL
      `).all() as Array<Record<string, unknown>>) {
        observe(row.userId, row.displayName, row.seenAt, 2);
      }
      for (const row of db.prepare(`
        SELECT added_by_oid AS userId, added_by_name AS displayName,
               COALESCE(last_event_at, first_seen_at) AS seenAt
          FROM conversations
         WHERE added_by_oid IS NOT NULL
      `).all() as Array<Record<string, unknown>>) {
        observe(row.userId, row.displayName, row.seenAt, 1);
      }

      const existing = new Set(
        (db.prepare('SELECT user_id AS userId FROM global_users').all() as Array<{ userId: string }>)
          .map((row) => row.userId.toLowerCase()),
      );
      const insert = db.prepare(`
        INSERT OR IGNORE INTO global_users
          (user_id, display_name, risk_count, blacklisted_at, blacklist_reason,
           created_at, updated_at, last_seen_at)
        VALUES (?, ?, 0, NULL, NULL, ?, ?, ?)
      `);
      for (const candidate of candidates.values()) {
        if (existing.has(candidate.userId)) continue;
        insert.run(
          candidate.userId,
          candidate.displayName,
          candidate.firstSeenAt,
          candidate.lastSeenAt,
          candidate.lastSeenAt,
        );
      }
    },
  },
  {
    version: 36,
    description: 'global_users: latest observed Teams MRI metadata, backfilled from conversation members',
    up: (db) => {
      const columns = db.prepare('PRAGMA table_info(global_users)').all() as { name: string }[];
      if (!columns.some((column) => column.name === 'latest_teams_mri')) {
        db.exec('ALTER TABLE global_users ADD COLUMN latest_teams_mri TEXT;');
      }
      if (!columns.some((column) => column.name === 'latest_teams_mri_at')) {
        db.exec('ALTER TABLE global_users ADD COLUMN latest_teams_mri_at INTEGER;');
      }

      const guidPattern = /^[0-9a-f]{8}-[0-9a-f]{4}-[0-9a-f]{4}-[0-9a-f]{4}-[0-9a-f]{12}$/i;
      const teamsMriPattern = /^(?:29:|8:orgid:)\S+$/i;
      const latest = new Map<string, { mri: string; seenAt: number }>();
      for (const row of db.prepare(`
        SELECT aad_oid AS userId, mri, last_seen_at AS seenAt
          FROM conversation_members
         WHERE aad_oid IS NOT NULL
      `).all() as Array<Record<string, unknown>>) {
        if (
          typeof row.userId !== 'string'
          || !guidPattern.test(row.userId)
          || typeof row.mri !== 'string'
          || !teamsMriPattern.test(row.mri)
        ) {
          continue;
        }
        const userId = row.userId.toLowerCase();
        const seenAt =
          typeof row.seenAt === 'number' && Number.isSafeInteger(row.seenAt) && row.seenAt >= 0
            ? row.seenAt
            : 0;
        const current = latest.get(userId);
        if (!current || seenAt > current.seenAt) {
          latest.set(userId, { mri: row.mri, seenAt });
        }
      }

      const update = db.prepare(`
        UPDATE global_users
           SET latest_teams_mri = ?,
               latest_teams_mri_at = ?
         WHERE lower(user_id) = ?
           AND (
             latest_teams_mri_at IS NULL
             OR latest_teams_mri_at < ?
           )
      `);
      for (const [userId, value] of latest) {
        update.run(value.mri, value.seenAt, userId, value.seenAt);
      }
    },
  },
  {
    version: 37,
    description: 'global user risk scoring: per-turn highest severity and fixed score cap',
    up: (db) => {
      db.exec(`
CREATE TABLE IF NOT EXISTS global_user_risk_turns (
  user_id     TEXT NOT NULL,
  turn_id     TEXT NOT NULL,
  severity    TEXT NOT NULL CHECK (severity IN ('medium', 'high')),
  points      INTEGER NOT NULL CHECK (points IN (5, 10)),
  reason      TEXT NOT NULL,
  recorded_at INTEGER NOT NULL,
  PRIMARY KEY (user_id, turn_id)
);
UPDATE global_users
   SET risk_count = 30
 WHERE risk_count > 30;
UPDATE global_users
   SET blacklisted_at = COALESCE(blacklisted_at, updated_at),
       blacklist_reason = COALESCE(blacklist_reason, 'risk score threshold reached')
 WHERE risk_count >= 30;
      `);
    },
  },
  {
    version: 39,
    description: "conversations: message_processing_mode — per-chat or channel-scope admission policy ('sequential' default, or 'steering')",
    up: (db) => {
      // v38 is already claimed by the superseded message-status PR stack.
      // Guarded because some migration tests rewind user_version.
      const cols = db.prepare('PRAGMA table_info(conversations)').all() as { name: string }[];
      if (!cols.some((c) => c.name === 'message_processing_mode')) {
        db.exec(`
ALTER TABLE conversations
  ADD COLUMN message_processing_mode TEXT NOT NULL DEFAULT 'sequential'
  CHECK (message_processing_mode IN ('sequential', 'steering'));
        `);
      }
    },
  },
  {
    version: 40,
    description: 'events: delivery_status — visible lifecycle for queued/admitted/answered/canceled/failed LLM-driving messages',
    up: (db) => {
      const cols = db.prepare('PRAGMA table_info(events)').all() as { name: string }[];
      if (!cols.some((c) => c.name === 'delivery_status')) {
        db.exec('ALTER TABLE events ADD COLUMN delivery_status TEXT;');
      }
    },
  },
  {
    version: 41,
    description: 'subagent_calls: local_turn_id — correlate local dispatches steered into one Copilot turn for restart recovery',
    up: (db) => {
      const columns = db.prepare('PRAGMA table_info(subagent_calls)').all() as { name: string }[];
      if (!columns.some((column) => column.name === 'local_turn_id')) {
        db.exec('ALTER TABLE subagent_calls ADD COLUMN local_turn_id TEXT;');
      }
      const uiColumns = db.prepare('PRAGMA table_info(local_ui_servers)').all() as { name: string }[];
      if (!uiColumns.some((column) => column.name === 'recovery_suppressed')) {
        db.exec('ALTER TABLE local_ui_servers ADD COLUMN recovery_suppressed INTEGER NOT NULL DEFAULT 0;');
      }
      db.exec('CREATE INDEX IF NOT EXISTS idx_subagent_calls_local_turn ON subagent_calls(local_turn_id);');
    },
  },
  {
    version: 42,
    description: 'conversations: portal_display_name — local-only channel thread tab label',
    up: (db) => {
      const columns = db.prepare('PRAGMA table_info(conversations)').all() as { name: string }[];
      if (!columns.some((column) => column.name === 'portal_display_name')) {
        db.exec('ALTER TABLE conversations ADD COLUMN portal_display_name TEXT;');
      }
    },
  },
  {
    version: 43,
    description: "conversations: reconcile portal_display_name and add steering_profile for guarded channel steering",
    up: (db) => {
      const cols = db.prepare('PRAGMA table_info(conversations)').all() as { name: string }[];
      if (!cols.some((c) => c.name === 'portal_display_name')) {
        db.exec('ALTER TABLE conversations ADD COLUMN portal_display_name TEXT;');
      }
      if (!cols.some((c) => c.name === 'steering_profile')) {
        db.exec(`
ALTER TABLE conversations
  ADD COLUMN steering_profile TEXT NOT NULL DEFAULT 'open'
  CHECK (steering_profile IN ('open', 'guarded'));
        `);
      }
    },
  },
  {
    version: 44,
    description: 'conversations: last successful conversation member snapshot',
    up: (db) => {
      db.exec('ALTER TABLE conversations ADD COLUMN members_fetched_at INTEGER;');
    },
  },
  {
    version: 45,
    description: 'consolidate channel post rosters and successful snapshot markers at the channel root',
    up: (db) => {
      interface Conversation {
        id: string;
        kind: string;
        tenant_id: string | null;
        service_url: string;
        first_seen_at: number;
        members_fetched_at: number | null;
      }
      interface Member {
        mri: string;
        aad_oid: string | null;
        display_name: string;
        last_seen_at: number;
      }
      const conversations = new Map(
        (db.prepare(`SELECT id, kind, tenant_id, service_url, first_seen_at, members_fetched_at
          FROM conversations ORDER BY first_seen_at, id`).all() as Conversation[])
          .map((row) => [row.id, row]),
      );
      const postsByRoot = new Map<string, Set<string>>();
      for (const row of conversations.values()) {
        const rootId = memberConversationId(row.id);
        if (row.kind !== 'channel' || rootId === row.id) continue;
        if (!postsByRoot.has(rootId)) postsByRoot.set(rootId, new Set());
        postsByRoot.get(rootId)!.add(row.id);
      }
      // Inbound sightings can precede (or outlive an early return before) the
      // conversation insert. Roster keys need no conversation FK or metadata.
      for (const { id } of db.prepare('SELECT DISTINCT conversation_id AS id FROM conversation_members').all() as { id: string }[]) {
        const rootId = memberConversationId(id);
        if (rootId === id || conversations.has(id)) continue;
        if (!postsByRoot.has(rootId)) postsByRoot.set(rootId, new Set());
        postsByRoot.get(rootId)!.add(id);
      }
      const readMembers = db.prepare(`SELECT mri, aad_oid, display_name, last_seen_at
        FROM conversation_members WHERE conversation_id = ?`);
      const writeMember = db.prepare(`
        INSERT INTO conversation_members (conversation_id, mri, aad_oid, display_name, last_seen_at)
        VALUES (?, ?, ?, ?, ?)
        ON CONFLICT(conversation_id, mri) DO UPDATE SET
          aad_oid = excluded.aad_oid, display_name = excluded.display_name, last_seen_at = excluded.last_seen_at
      `);
      for (const [rootId, postIds] of postsByRoot) {
        const root = conversations.get(rootId);
        const posts = [...postIds].map((id) => conversations.get(id)).filter((row): row is Conversation => !!row);
        const tenants = new Set([root, ...posts].flatMap((row) => row?.tenant_id ? [row.tenant_id] : []));
        if (tenants.size > 1) {
          throw new Error(`channel member migration tenant mismatch: ${rootId}`);
        }
        if (root && root.kind !== 'channel' && root.kind !== 'unknown') {
          throw new Error(`channel member migration root kind mismatch: ${rootId}`);
        }
        if (!root && posts.length > 0) {
          const source = posts[0]!;
          db.prepare(`
            INSERT INTO conversations (id, kind, service_url, tenant_id, first_seen_at,
                                       enabled, agent_id, allowed_sub_agents_json)
            VALUES (?, 'channel', ?, ?, ?, 1, 'agent.default', '[]')
          `).run(rootId, source.service_url, source.tenant_id, source.first_seen_at);
        }
        // Select each field independently: a newer empty sighting must not hide
        // an older real name/AAD, even when the root has the newest timestamp.
        const sightings = [rootId, ...postIds].flatMap((id) => readMembers.all(id) as Member[])
          .sort((a, b) => b.last_seen_at - a.last_seen_at);
        const merged = new Map<string, Member>();
        for (const row of sightings) {
          const current = merged.get(row.mri);
          if (!current) {
            merged.set(row.mri, { ...row, aad_oid: row.aad_oid?.trim() ? row.aad_oid : null });
          } else {
            if (!current.display_name.trim() && row.display_name.trim()) current.display_name = row.display_name;
            if (!current.aad_oid && row.aad_oid?.trim()) current.aad_oid = row.aad_oid;
          }
        }
        for (const row of merged.values()) {
          writeMember.run(rootId, row.mri, row.aad_oid, row.display_name, row.last_seen_at);
        }
        const fetchedAt = [root, ...posts].reduce<number | null>((latest, row) => {
          const at = row?.members_fetched_at;
          return at == null ? latest : latest === null ? at : Math.max(latest, at);
        }, null);
        db.prepare('UPDATE conversations SET members_fetched_at = ? WHERE id = ?').run(fetchedAt, rootId);
        for (const postId of postIds) {
          db.prepare('DELETE FROM conversation_members WHERE conversation_id = ?').run(postId);
          db.prepare('UPDATE conversations SET members_fetched_at = NULL WHERE id = ?').run(postId);
        }
      }
    },
  },
];

MIGRATIONS.push({
  version: 47,
  description: 'per-conversation plugins and migrate Twin-Orchestrator from the MCP toggle',
  up: db => {
    const columns = db.prepare('PRAGMA table_info(conversations)').all() as { name: string }[];
    if (!columns.some(column => column.name === 'enabled_plugins_json')) {
      db.exec('ALTER TABLE conversations ADD COLUMN enabled_plugins_json TEXT;');
    }
    db.exec(`
      UPDATE conversations SET enabled_plugins_json = '["twin-orchestrator"]'
       WHERE enabled_plugins_json IS NULL AND EXISTS (
         SELECT 1 FROM json_each(CASE WHEN json_valid(enabled_builtin_mcp_json)
           THEN enabled_builtin_mcp_json ELSE '[]' END) WHERE value = 'twin-orchestrator'
       );
      UPDATE conversations SET enabled_builtin_mcp_json = (
        SELECT json_group_array(value) FROM json_each(conversations.enabled_builtin_mcp_json)
         WHERE value != 'twin-orchestrator'
      ) WHERE enabled_plugins_json IS NOT NULL;
    `);
  },
});

MIGRATIONS.push({
  version: 48,
  description: 'persist Graph team IDs received in channel activity metadata',
  up: db => {
    const columns = db.prepare('PRAGMA table_info(conversations)').all() as { name: string }[];
    if (!columns.some(column => column.name === 'teams_team_id')) {
      db.exec('ALTER TABLE conversations ADD COLUMN teams_team_id TEXT;');
    }
  },
});

MIGRATIONS.push({
  version: 49,
  description: 'durable bot message inbox and outbox',
  up: db => db.exec(`
    CREATE TABLE IF NOT EXISTS bot_message_deliveries (
      id TEXT NOT NULL,
      direction TEXT NOT NULL CHECK(direction IN ('in','out')),
      payload_json TEXT NOT NULL,
      status TEXT NOT NULL,
      conversation_id TEXT,
      session_id TEXT,
      notification_id TEXT,
      attempts INTEGER NOT NULL DEFAULT 0,
      next_attempt_at INTEGER NOT NULL DEFAULT 0,
      error TEXT,
      created_at INTEGER NOT NULL,
      updated_at INTEGER NOT NULL,
      PRIMARY KEY(id, direction)
    );
    CREATE INDEX IF NOT EXISTS idx_bot_message_delivery_due
      ON bot_message_deliveries(direction, status, next_attempt_at);
  `),
});

MIGRATIONS.push({
  version: 50,
  description: 'outgoing bot cards and receiver-driven receipt notifications',
  up: db => db.exec(`
    CREATE TABLE bot_message_updates (
      id TEXT NOT NULL,
      direction TEXT NOT NULL CHECK(direction IN ('in','out')),
      state TEXT NOT NULL DEFAULT 'pending',
      revision INTEGER NOT NULL DEFAULT 1,
      snapshot_json TEXT,
      card_id TEXT,
      attempts INTEGER NOT NULL DEFAULT 0,
      next_attempt_at INTEGER NOT NULL DEFAULT 0,
      error TEXT,
      PRIMARY KEY(id, direction),
      FOREIGN KEY(id, direction) REFERENCES bot_message_deliveries(id, direction) ON DELETE CASCADE
    );
    CREATE INDEX idx_bot_message_update_due ON bot_message_updates(state, next_attempt_at);
  `),
});

MIGRATIONS.push({
  version: 51,
  description: 'immutable originating reply results',
  up: db => {
    db.exec(`
      CREATE TABLE IF NOT EXISTS reply_results (
        sequence INTEGER PRIMARY KEY AUTOINCREMENT,
        result_id TEXT NOT NULL UNIQUE,
        conversation_id TEXT NOT NULL REFERENCES conversations(id) ON DELETE CASCADE,
        origin_event_id TEXT NOT NULL,
        blocks_json TEXT,
        error_code TEXT CHECK(error_code = 'RESULT_TOO_LARGE'),
        occurred_at INTEGER NOT NULL,
        UNIQUE(conversation_id, origin_event_id),
        CHECK((blocks_json IS NOT NULL AND error_code IS NULL) OR (blocks_json IS NULL AND error_code IS NOT NULL))
      );
      CREATE INDEX IF NOT EXISTS idx_reply_results_conversation ON reply_results(conversation_id, sequence);
    `);
  },
});

MIGRATIONS.push({
  version: 56,
  description: 'personal chat config scopes and explicit session membership',
  up: db => db.exec(`
    ALTER TABLE conversations ADD COLUMN personal_chat_key TEXT;
    ALTER TABLE conversations ADD COLUMN personal_scope_id TEXT REFERENCES conversations(id);
    ALTER TABLE conversations ADD COLUMN personal_config_source_id TEXT REFERENCES conversations(id);
    ALTER TABLE conversations ADD COLUMN personal_cross_permissions_json TEXT;
    CREATE INDEX idx_conversations_personal_key ON conversations(personal_chat_key);
    CREATE INDEX idx_conversations_personal_scope ON conversations(personal_scope_id);
  `),
});

MIGRATIONS.push({
  version: 57,
  description: 'channel connector metadata and observed root post titles',
  up: db => {
    const columns = db.prepare('PRAGMA table_info(conversations)').all() as { name: string }[];
    for (const [name, type] of [
      ['channel_metadata_json', 'TEXT'], ['thread_title', 'TEXT'],
      ['thread_title_source', "TEXT CHECK(thread_title_source IN ('subject', 'root-message'))"],
    ]) {
      if (!columns.some(column => column.name === name)) db.exec(`ALTER TABLE conversations ADD COLUMN ${name} ${type}`);
    }
  },
});

MIGRATIONS.push({
  version: 58,
  description: 'per-chat working directory override (channel threads inherit their channel scope)',
  up: db => {
    const columns = db.prepare('PRAGMA table_info(conversations)').all() as { name: string }[];
    if (!columns.some((column) => column.name === 'workspace_dir')) {
      db.exec('ALTER TABLE conversations ADD COLUMN workspace_dir TEXT');
    }
  },
});

MIGRATIONS.push({
  version: 59,
  description: 'per-chat Copilot agent selection (channel threads inherit their channel scope)',
  up: db => {
    const columns = db.prepare('PRAGMA table_info(conversations)').all() as { name: string }[];
    if (!columns.some((column) => column.name === 'agent_name')) {
      db.exec('ALTER TABLE conversations ADD COLUMN agent_name TEXT');
    }
  },
});

MIGRATIONS.push({
  version: 60,
  description: 'channel-thread Copilot session agent override',
  up: db => {
    const columns = db.prepare('PRAGMA table_info(conversations)').all() as { name: string }[];
    if (!columns.some((column) => column.name === 'session_agent_name')) {
      db.exec('ALTER TABLE conversations ADD COLUMN session_agent_name TEXT');
    }
  },
});

MIGRATIONS.push({
  version: 62,
  description: 'standalone command receipts, history and native model; reconcile main chat fields',
  up: db => {
    // The earlier feature branch used 58-61 without main's 58-60 chat fields.
    const chatColumns = db.prepare('PRAGMA table_info(conversations)').all() as { name: string }[];
    for (const name of ['workspace_dir', 'agent_name', 'session_agent_name']) {
      if (!chatColumns.some(column => column.name === name))
        db.exec(`ALTER TABLE conversations ADD COLUMN ${name} TEXT`);
    }
    const sessionColumns = db.prepare('PRAGMA table_info(conversation_sessions)').all() as { name: string }[];
    if (!sessionColumns.some(column => column.name === 'sdk_model_selected'))
      db.exec('ALTER TABLE conversation_sessions ADD COLUMN sdk_model_selected INTEGER NOT NULL DEFAULT 0');
    db.exec(`
      CREATE TABLE IF NOT EXISTS teams_command_receipts (
        id TEXT PRIMARY KEY,
        fingerprint TEXT NOT NULL,
        result_json TEXT,
        created_at INTEGER NOT NULL
      );
      CREATE TABLE IF NOT EXISTS conversation_commands (
        sequence INTEGER PRIMARY KEY AUTOINCREMENT,
        id TEXT NOT NULL UNIQUE,
        fingerprint TEXT NOT NULL,
        bot_id TEXT NOT NULL,
        actor_oid TEXT NOT NULL,
        conversation_id TEXT NOT NULL,
        source TEXT NOT NULL CHECK(source IN ('teams', 'console')),
        command TEXT NOT NULL,
        scope TEXT NOT NULL CHECK(scope IN ('conversation', 'bot')),
        status TEXT NOT NULL CHECK(status IN ('running', 'completed', 'failed', 'confirmation-required', 'unknown')),
        result_json TEXT,
        created_at INTEGER NOT NULL,
        finished_at INTEGER
      );
      CREATE INDEX IF NOT EXISTS idx_conversation_commands_history
        ON conversation_commands(conversation_id, sequence);
    `);
  },
});

MIGRATIONS.push({
  version: 63,
  description: 'receiver-local bot identities and shared owner risk attribution',
  up: db => {
    const columns = db.prepare('PRAGMA table_info(global_users)').all() as { name: string }[];
    if (!columns.some(column => column.name === 'bot_id')) db.exec('ALTER TABLE global_users ADD COLUMN bot_id TEXT');
    if (!columns.some(column => column.name === 'owner_user_id')) {
      db.exec('ALTER TABLE global_users ADD COLUMN owner_user_id TEXT REFERENCES global_users(user_id)');
    }
    db.exec(`
      CREATE UNIQUE INDEX IF NOT EXISTS idx_global_users_bot ON global_users(bot_id) WHERE bot_id IS NOT NULL;
      CREATE INDEX IF NOT EXISTS idx_global_users_owner ON global_users(owner_user_id);
    `);
    const bots = db.prepare(`
      SELECT mri, display_name AS name, max(last_seen_at) AS seen
        FROM conversation_members WHERE lower(mri) LIKE '28:%' GROUP BY lower(mri)
    `).all() as { mri: string; name: string; seen: number }[];
    const insert = db.prepare(`
      INSERT OR IGNORE INTO global_users
        (user_id, display_name, risk_count, created_at, updated_at, last_seen_at,
         bot_id, latest_teams_mri, latest_teams_mri_at)
      VALUES (?, ?, 0, ?, ?, ?, ?, ?, ?)
    `);
    for (const bot of bots) {
      const id = bot.mri.slice(3).toLowerCase();
      if (/^[0-9a-f]{8}(?:-[0-9a-f]{4}){3}-[0-9a-f]{12}$/.test(id)) {
        insert.run(`bot:${id}`, bot.name, bot.seen, bot.seen, bot.seen, id, `28:${id}`, bot.seen);
      }
    }
  },
});

MIGRATIONS.push({
  version: 64,
  description: 'receiver-local allowlist admission independent of risk protection',
  up: db => {
    const columns = db.prepare('PRAGMA table_info(global_users)').all() as { name: string }[];
    if (columns.some(column => column.name === 'blacklisted_at')) {
      db.exec('ALTER TABLE global_users RENAME COLUMN blacklisted_at TO blocked_at');
    }
    if (columns.some(column => column.name === 'blacklist_reason')) {
      db.exec('ALTER TABLE global_users RENAME COLUMN blacklist_reason TO block_reason');
    }
    db.exec(`
      DROP INDEX IF EXISTS idx_global_users_blacklisted;
      CREATE INDEX IF NOT EXISTS idx_global_users_blocked ON global_users(blocked_at);
    `);
    if (!columns.some(column => column.name === 'allowed_at')) {
      db.exec('ALTER TABLE global_users ADD COLUMN allowed_at INTEGER');
    }
    if (!columns.some(column => column.name === 'access_requested_at')) {
      db.exec('ALTER TABLE global_users ADD COLUMN access_requested_at INTEGER');
    }
    db.exec(`
      CREATE TABLE IF NOT EXISTS user_access_settings (
        id INTEGER PRIMARY KEY CHECK (id = 1),
        mode TEXT NOT NULL CHECK (mode IN ('open', 'allowlist'))
      );
      INSERT OR IGNORE INTO user_access_settings (id, mode) VALUES (1, 'allowlist');
    `);
  },
});

MIGRATIONS.push({
  version: 65,
  description: 'preserve effective blocks before separating per-identity mode states',
  up: db => {
    db.exec(`
      UPDATE global_users AS bot SET
        blocked_at = COALESCE((SELECT blocked_at FROM global_users WHERE user_id = bot.owner_user_id), blocked_at),
        block_reason = COALESCE((SELECT block_reason FROM global_users WHERE user_id = bot.owner_user_id), block_reason)
      WHERE owner_user_id IS NOT NULL;
      UPDATE global_users SET allowed_at = NULL WHERE blocked_at IS NOT NULL;
    `);
  },
});

MIGRATIONS.push({
  version: 71,
  description: 'per-channel switch for the channel workspace file tools',
  up: db => {
    const columns = db.prepare('PRAGMA table_info(conversations)').all() as { name: string }[];
    if (columns.some(column => column.name === 'channel_workspace_enabled')) return;
    db.exec('ALTER TABLE conversations ADD COLUMN channel_workspace_enabled INTEGER NOT NULL DEFAULT 0;');
  },
});

MIGRATIONS.push({
  version: 72,
  description: 'completed-turn credit telemetry by caller identity',
  up: db => {
    db.exec(`
      CREATE TABLE IF NOT EXISTS user_telemetry (
        conversation_id TEXT NOT NULL,
        turn_id TEXT NOT NULL,
        identity_id TEXT NOT NULL,
        started_at INTEGER NOT NULL,
        finished_at INTEGER NOT NULL,
        credit_nano INTEGER NOT NULL CHECK(credit_nano>=0),
        PRIMARY KEY(conversation_id,turn_id)
      );
      CREATE INDEX IF NOT EXISTS user_telemetry_identity_time ON user_telemetry(identity_id,finished_at);
      CREATE INDEX IF NOT EXISTS user_telemetry_time ON user_telemetry(finished_at);
    `);
  },
});

MIGRATIONS.push({
  version: 73,
  description: 'retired message-check budget migration (reserved version)',
  up: () => {},
});

MIGRATIONS.push({
  version: 74,
  description: 'outbound native text review setting on conversation configuration scopes',
  up: db => {
    const columns = db.pragma('table_info(conversations)') as Array<{ name: string }>;
    if (!columns.some(column => column.name === 'outbound_rai_enabled')) {
      db.exec('ALTER TABLE conversations ADD COLUMN outbound_rai_enabled INTEGER NOT NULL DEFAULT 0');
    }
  },
});

MIGRATIONS.push({
  version: 75,
  description: 'PoC two-bot session collaboration thread bindings',
  up: db => {
    db.exec('ALTER TABLE conversations ADD COLUMN collaboration_peer_id TEXT');
    db.exec('ALTER TABLE conversations ADD COLUMN collaboration_parent_id TEXT');
  },
});

MIGRATIONS.push({
  version: 76,
  description: 'owned main-session TUI endpoints surviving Twin process restarts',
  up: db => db.exec(`
    CREATE TABLE IF NOT EXISTS main_ui_servers (
      conversation_id TEXT PRIMARY KEY,
      session_id TEXT,
      host TEXT NOT NULL CHECK(host = '127.0.0.1'),
      port INTEGER NOT NULL CHECK(port BETWEEN 1 AND 65535),
      pid INTEGER NOT NULL CHECK(pid > 0)
    );
  `),
});

MIGRATIONS.push({
  version: 77,
  description: 'default-off channel memory setting (memory content remains Markdown)',
  up: db => {
    db.exec('ALTER TABLE conversations ADD COLUMN channel_memory_enabled INTEGER NOT NULL DEFAULT 0');
  },
});

MIGRATIONS.push({
  version: 78,
  description: 'persist the actual Copilot session store independently of collaboration lineage',
  up: db => db.exec('ALTER TABLE conversations ADD COLUMN session_config_directory TEXT'),
});

MIGRATIONS.push({
  version: 79,
  description: 'Owner channel-memory learning receipts and topic-scoped recovery',
  up: db => db.exec(`
    CREATE TABLE channel_memory_scopes (
      scope_id TEXT PRIMARY KEY,
      namespace TEXT NOT NULL,
      bot_app_id TEXT NOT NULL,
      owner_aad_id TEXT NOT NULL,
      tenant_id TEXT NOT NULL,
      channel_id TEXT NOT NULL,
      generation INTEGER NOT NULL DEFAULT 0,
      revoked_at INTEGER
    );
    CREATE INDEX channel_memory_scope_channel ON channel_memory_scopes(bot_app_id, owner_aad_id, tenant_id, channel_id);
    CREATE TABLE channel_memory_sources (
      scope_id TEXT NOT NULL REFERENCES channel_memory_scopes(scope_id),
      source_id TEXT NOT NULL,
      conversation_id TEXT NOT NULL,
      generation INTEGER NOT NULL,
      fingerprint TEXT NOT NULL,
      payload_json TEXT,
      state TEXT NOT NULL CHECK(state IN ('admitted','ready','extracting','committing','saved','noop','failed','revoked')),
      attempts INTEGER NOT NULL DEFAULT 0,
      intent_id TEXT,
      error_code TEXT,
      created_at INTEGER NOT NULL,
      updated_at INTEGER NOT NULL,
      topic_sequence INTEGER NOT NULL DEFAULT 0,
      batch_id TEXT,
      PRIMARY KEY(scope_id, source_id)
    );
    CREATE INDEX channel_memory_source_work ON channel_memory_sources(scope_id, state, created_at);
    CREATE INDEX channel_memory_source_batch ON channel_memory_sources(scope_id, batch_id, state);
    CREATE TABLE channel_memory_intents (
      intent_id TEXT PRIMARY KEY,
      scope_id TEXT NOT NULL REFERENCES channel_memory_scopes(scope_id),
      generation INTEGER NOT NULL,
      kind TEXT NOT NULL CHECK(kind IN ('automatic','manual-create','manual-replace','manual-delete')),
      plan_json TEXT,
      state TEXT NOT NULL CHECK(state IN ('prepared','writing','done','conflict','revoked')),
      error_code TEXT,
      created_at INTEGER NOT NULL,
      updated_at INTEGER NOT NULL
    );
    CREATE INDEX channel_memory_intent_work ON channel_memory_intents(scope_id, state, created_at);
    CREATE TABLE channel_memory_topic_revisions (
      sequence INTEGER PRIMARY KEY AUTOINCREMENT,
      scope_id TEXT NOT NULL REFERENCES channel_memory_scopes(scope_id),
      file TEXT NOT NULL,
      origin_event_id TEXT,
      UNIQUE(scope_id, file)
    );
    CREATE INDEX channel_memory_topic_sequence ON channel_memory_topic_revisions(scope_id, sequence);
  `),
});

MIGRATIONS.push({
  version: 80,
  description: 'add non-Owner memory proposals and Owner approval after the Owner-only layer',
  up: db => db.exec(`
    ALTER TABLE channel_memory_sources ADD COLUMN approval_required INTEGER NOT NULL DEFAULT 1 CHECK(approval_required IN (0,1));
    CREATE TABLE channel_memory_intents_with_approval (
      intent_id TEXT PRIMARY KEY,
      scope_id TEXT NOT NULL REFERENCES channel_memory_scopes(scope_id),
      generation INTEGER NOT NULL,
      kind TEXT NOT NULL CHECK(kind IN ('automatic','manual-create','manual-replace','manual-delete')),
      plan_json TEXT,
      state TEXT NOT NULL CHECK(state IN ('prepared','awaiting-approval','writing','done','rejected','superseded','conflict','revoked')),
      error_code TEXT,
      created_at INTEGER NOT NULL,
      updated_at INTEGER NOT NULL
    );
    INSERT INTO channel_memory_intents_with_approval SELECT * FROM channel_memory_intents;
    DROP TABLE channel_memory_intents;
    ALTER TABLE channel_memory_intents_with_approval RENAME TO channel_memory_intents;
    CREATE INDEX channel_memory_intent_work ON channel_memory_intents(scope_id, state, created_at);
  `),
});

MIGRATIONS.push({
  version: 81,
  description: 'preserve explicit channel memory choices separately from the update-channel default',
  up: db => db.exec(`
    ALTER TABLE conversations ADD COLUMN channel_memory_override INTEGER
      CHECK(channel_memory_override IS NULL OR channel_memory_override IN (0,1));
    UPDATE conversations SET channel_memory_override = channel_memory_enabled;
  `),
});

MIGRATIONS.push({
  version: 82,
  description: 'allow legacy workspace off values to follow the Preview default',
  up: db => db.exec(`
    ALTER TABLE conversations ADD COLUMN channel_workspace_override INTEGER
      CHECK(channel_workspace_override IS NULL OR channel_workspace_override IN (0,1));
    UPDATE conversations SET channel_workspace_override = 1 WHERE channel_workspace_enabled = 1;
  `),
});

MIGRATIONS.push({
  version: 83,
  description: 'persist scoped Wiki proposals and conditional publication receipts',
  up: db => db.exec(`CREATE TABLE wiki_proposals (
    id TEXT PRIMARY KEY, scope TEXT NOT NULL, generation TEXT NOT NULL,
    status TEXT NOT NULL, payload TEXT NOT NULL, notification_claimed INTEGER NOT NULL DEFAULT 0, UNIQUE(scope, generation)
  )`),
});

MIGRATIONS.push({
  version: 84,
  description: 'retain the configuring caller for scheduled tool policy',
  up: db => db.exec('ALTER TABLE schedules ADD COLUMN tool_caller_json TEXT;'),
});

MIGRATIONS.push({
  version: 85,
  description: 'retain the initiating caller for sub-agent continuations',
  up: db => db.exec('ALTER TABLE subagent_calls ADD COLUMN tool_caller_json TEXT;'),
});

MIGRATIONS.push({
  version: 88,
  description: 'store owner-assigned collaboration roles on existing identities',
  up: db => db.exec(`
    ALTER TABLE global_users ADD COLUMN role_name TEXT;
    ALTER TABLE global_users ADD COLUMN role_instructions TEXT
      CHECK ((role_name IS NULL AND role_instructions IS NULL)
        OR (role_name IS NOT NULL AND role_instructions IS NOT NULL));
  `),
});

MIGRATIONS.push({
  version: 89,
  description: 'store scheduled authorization references with their tasks',
  up: db => {
    // Earlier builds used version 86; do not replace their saved or cleared references.
    if (db.prepare("SELECT 1 FROM pragma_table_info('schedules') WHERE name='authorization_source_json'").get()) return;
    db.exec('ALTER TABLE schedules ADD COLUMN authorization_source_json TEXT;');
    const marker = db.prepare(`SELECT source, actor_kind AS actorKind, kind, raw_json AS rawJson
      FROM events WHERE id = ?`);
    const save = db.prepare('UPDATE schedules SET authorization_source_json = ? WHERE id = ?');
    for (const { id } of db.prepare('SELECT id FROM schedules').all() as { id: string }[]) {
      // Preserve references written by the earlier, unreleased event-marker layout.
      const previous = marker.get(`schedule_authorization_${createHash('sha256').update(id).digest('hex')}`) as
        { source: string; actorKind: string; kind: string; rawJson: string } | undefined;
      if (!previous) continue;
      if (previous.source !== 'system' || previous.actorKind !== 'system' || previous.kind !== 'scheduleAuthorization') {
        throw new Error('Scheduled authorization migration requires a host-owned source binding.');
      }
      const binding = JSON.parse(previous.rawJson).scheduleAuthorization;
      if (binding?.scheduleId !== id || binding.source === undefined) {
        throw new Error('Scheduled authorization migration found an invalid source binding.');
      }
      save.run(binding.source === null ? null : JSON.stringify(binding.source), id);
    }
  },
});

MIGRATIONS.push({
  version: 90,
  description: 'retain root and current-branch memory admission boundaries',
  up: db => db.exec(`
    ALTER TABLE channel_memory_sources ADD COLUMN root_enabled INTEGER NOT NULL DEFAULT 0 CHECK(root_enabled IN (0,1));
    ALTER TABLE channel_memory_sources ADD COLUMN current_enabled INTEGER NOT NULL DEFAULT 1 CHECK(current_enabled IN (0,1));
    ALTER TABLE channel_memory_scopes ADD COLUMN source_kind TEXT NOT NULL DEFAULT 'channel' CHECK(source_kind IN ('channel','personal'));
  `),
});

MIGRATIONS.push({
  version: 94,
  description: 'retain coalesced Wiki capture cutoffs across process restarts',
  up: db => db.exec(`CREATE TABLE IF NOT EXISTS wiki_capture_jobs (
    owner_id TEXT NOT NULL, conversation_id TEXT NOT NULL, cutoff_id TEXT NOT NULL,
    payload TEXT, completed_id TEXT, first_pending_at INTEGER NOT NULL, due_at INTEGER,
    attempts INTEGER NOT NULL DEFAULT 0, last_error TEXT,
    PRIMARY KEY(owner_id, conversation_id)
  )`),
});

MIGRATIONS.push({
  version: 95,
  description: 'retain native provider delivery operations and owned message revisions',
  up: db => db.exec(`CREATE TABLE provider_deliveries (
    id TEXT PRIMARY KEY, bot_app_id TEXT NOT NULL, provider_id TEXT NOT NULL,
    operation_key TEXT NOT NULL, action TEXT NOT NULL CHECK(action IN ('send','update')),
    destination_id TEXT NOT NULL, request_hash TEXT NOT NULL, request_json TEXT NOT NULL,
    source_event_id TEXT NOT NULL, state TEXT NOT NULL CHECK(state IN ('pending','unknown','confirmed','not_sent')),
    message_ref TEXT NOT NULL, message_id TEXT, revision INTEGER NOT NULL, message_revision INTEGER NOT NULL,
    reason_code TEXT, created_at INTEGER NOT NULL,
    UNIQUE(bot_app_id,provider_id,operation_key)
  );
  CREATE INDEX provider_delivery_message ON provider_deliveries(message_ref,action,state);`),
});

MIGRATIONS.push({
  version: 97,
  description: 'repair missing collaboration bindings in databases already stamped past v75',
  up: db => {
    const columns = db.pragma('table_info(conversations)') as Array<{ name: string }>;
    for (const name of ['collaboration_peer_id', 'collaboration_parent_id']) {
      if (!columns.some(column => column.name === name)) {
        db.exec(`ALTER TABLE conversations ADD COLUMN ${name} TEXT`);
      }
    }
  },
});

MIGRATIONS.push({
  version: 99,
  description: 'retain the last Owner decision independently of automatic memory revisions',
  up: db => {
    // Preserve watermarks created by earlier isolated Dream builds.
    if (db.prepare("SELECT 1 FROM pragma_table_info('channel_memory_topic_revisions') WHERE name='owner_sequence'").get()) return;
    db.exec(`
      ALTER TABLE channel_memory_topic_revisions ADD COLUMN owner_sequence INTEGER NOT NULL DEFAULT 0;
      UPDATE channel_memory_topic_revisions SET owner_sequence=sequence;
    `);
  },
});

MIGRATIONS.push({
  version: 100,
  description: 'bind chat message threads to their main conversation and Teams address',
  up: db => db.exec(`ALTER TABLE conversations ADD COLUMN chat_parent_id TEXT REFERENCES conversations(id);
    ALTER TABLE conversations ADD COLUMN teams_chat_id TEXT;
    ALTER TABLE conversations ADD COLUMN chat_root_message_id TEXT;
    CREATE UNIQUE INDEX conversation_chat_thread ON conversations(teams_chat_id, chat_root_message_id)
      WHERE chat_parent_id IS NOT NULL AND chat_root_message_id IS NOT NULL;`),
});

MIGRATIONS.push({
  version: 101,
  description: 'batch completed capture sources with durable deadlines',
  up: db => {
    const columns = db.pragma('table_info(channel_memory_sources)') as Array<{ name: string }>;
    for (const [name, type] of Object.entries({
      ready_at: 'INTEGER', due_at: 'INTEGER', round_id: 'TEXT', capture_session: 'TEXT', capture_model: 'TEXT',
    })) {
      if (!columns.some(column => column.name === name)) db.exec(`ALTER TABLE channel_memory_sources ADD COLUMN ${name} ${type}`);
    }
    db.exec('CREATE INDEX IF NOT EXISTS channel_memory_source_due ON channel_memory_sources(scope_id,state,due_at)');
    if (!db.prepare("SELECT 1 FROM pragma_table_info('wiki_capture_jobs') WHERE name='epoch'").get()) {
      db.exec('ALTER TABLE wiki_capture_jobs ADD COLUMN epoch INTEGER NOT NULL DEFAULT 0');
    }
  },
});

MIGRATIONS.push({
  version: 102,
  description: 'repair chat thread bindings skipped by isolated capture migration 101',
  up: db => {
    const columns = db.pragma('table_info(conversations)') as Array<{ name: string }>;
    for (const [name, type] of Object.entries({
      chat_parent_id: 'TEXT REFERENCES conversations(id)', teams_chat_id: 'TEXT', chat_root_message_id: 'TEXT',
    })) {
      if (!columns.some(column => column.name === name)) db.exec(`ALTER TABLE conversations ADD COLUMN ${name} ${type}`);
    }
    db.exec(`CREATE UNIQUE INDEX IF NOT EXISTS conversation_chat_thread ON conversations(teams_chat_id,chat_root_message_id)
      WHERE chat_parent_id IS NOT NULL AND chat_root_message_id IS NOT NULL`);
  },
});

MIGRATIONS.push({
  version: 103,
  description: 'persist active native diagnostic tasks across worker and process restarts',
  up: db => db.exec(`CREATE TABLE IF NOT EXISTS active_diagnostic_tasks (
    call_id TEXT PRIMARY KEY,
    conversation_id TEXT NOT NULL,
    session_id TEXT NOT NULL,
    created_at INTEGER NOT NULL
  );
  CREATE INDEX IF NOT EXISTS idx_active_diagnostic_tasks_conv
    ON active_diagnostic_tasks(conversation_id, created_at);`),
});

MIGRATIONS.push({
  version: 104,
  description: 'schedules opt-in latest-successor coalescing and pending_events admission fences',
  up: db => {
    const schedCols = db.pragma('table_info(schedules)') as Array<{ name: string }>;
    if (!schedCols.some(c => c.name === 'coalesce_latest')) {
      db.exec('ALTER TABLE schedules ADD COLUMN coalesce_latest INTEGER NOT NULL DEFAULT 0');
    }
    const pendingCols = db.pragma('table_info(pending_events)') as Array<{ name: string }>;
    for (const [name, ddl] of Object.entries({
      admission_state: "TEXT NOT NULL DEFAULT 'unknown'",
      admitted_at: 'INTEGER',
      coalesce_key: 'TEXT',
    })) {
      if (!pendingCols.some(c => c.name === name)) {
        db.exec(`ALTER TABLE pending_events ADD COLUMN ${name} ${ddl}`);
      }
    }
  },
});

const ledgerMigration: Migration = {
  version: 105,
  description: 'record migration identities and reject version collisions',
  up: db => db.exec(`CREATE TABLE IF NOT EXISTS schema_migrations (
    version INTEGER PRIMARY KEY,
    description TEXT NOT NULL,
    hash TEXT NOT NULL,
    applied_at INTEGER NOT NULL,
    backfilled INTEGER NOT NULL DEFAULT 0 CHECK (backfilled IN (0, 1))
  )`),
};
MIGRATIONS.push(ledgerMigration);

// 106: Dedicated durable queue for working-hours inbound and outbound holds (#552).
// Kept separate from `pending_events` (which cancelLeftoverQueueOnBoot clears)
// and ordinary `events` (so held messages never leak into EventsRepo.listUndelivered).
MIGRATIONS.push({
  version: 106,
  description: 'Add working_hours_queue table for working-hours inbound and outbound holds (#552)',
  up: db => {
    db.exec(`
      CREATE TABLE IF NOT EXISTS working_hours_queue (
        id              TEXT PRIMARY KEY,
        idempotency_key TEXT NOT NULL UNIQUE,
        payload_hash    TEXT NOT NULL,
        direction       TEXT NOT NULL CHECK (direction IN ('inbound', 'outbound')),
        source_type     TEXT NOT NULL,
        conversation_id TEXT NOT NULL,
        sender_key      TEXT NOT NULL,
        actor_name      TEXT,
        status          TEXT NOT NULL CHECK (status IN ('queued', 'claimed', 'done', 'expired', 'needs_owner', 'dropped')),
        payload_json    TEXT NOT NULL,
        created_at      INTEGER NOT NULL,
        expires_at      INTEGER NOT NULL,
        claimed_at      INTEGER,
        completed_at    INTEGER,
        error_text      TEXT
      );
      CREATE INDEX IF NOT EXISTS idx_whq_status_created
        ON working_hours_queue(status, created_at);
      CREATE INDEX IF NOT EXISTS idx_whq_conv_status_created
        ON working_hours_queue(conversation_id, status, created_at);
      CREATE INDEX IF NOT EXISTS idx_whq_sender_status_created
        ON working_hours_queue(sender_key, status, created_at);
    `);
  },
});

MIGRATIONS.push({
  version: 107,
  description: 'identity credit ceilings over completed-turn usage',
  up: db => {
    db.exec(`
      CREATE TABLE IF NOT EXISTS identity_credit_limits (
        identity_id TEXT PRIMARY KEY,
        limit_nano INTEGER NOT NULL CHECK(limit_nano>=0)
      );
      CREATE TABLE IF NOT EXISTS external_credit_limit (
        id INTEGER PRIMARY KEY CHECK(id=1),
        limit_nano INTEGER CHECK(limit_nano>=0)
      );
      INSERT OR IGNORE INTO external_credit_limit(id,limit_nano) VALUES (1,NULL);
    `);
  },
});

MIGRATIONS.push({
  version: 108,
  description: 'Add workflow_monitors table for Super Session external item monitoring',
  up: db => {
    db.exec(`
      CREATE TABLE IF NOT EXISTS workflow_monitors (
        id TEXT PRIMARY KEY,
        conversation_id TEXT NOT NULL,
        kind TEXT NOT NULL CHECK (kind IN ('github_pr', 'github_issue', 'ado_pr', 'ado_workitem')),
        target_key TEXT NOT NULL,
        target_json TEXT NOT NULL,
        display_key TEXT NOT NULL,
        url TEXT NOT NULL,
        watch_events_json TEXT NOT NULL,
        poll_interval_sec INTEGER NOT NULL DEFAULT 180 CHECK (poll_interval_sec BETWEEN 60 AND 3600),
        auto_stop_on_terminal INTEGER NOT NULL DEFAULT 1 CHECK (auto_stop_on_terminal IN (0, 1)),
        action_hint TEXT,
        status TEXT NOT NULL DEFAULT 'active' CHECK (status IN ('active', 'paused', 'completed', 'error')),
        health TEXT NOT NULL DEFAULT 'ok' CHECK (health IN ('ok', 'rate_limited', 'auth_error', 'error')),
        last_snapshot_json TEXT,
        last_etag TEXT,
        delivered_keys_json TEXT NOT NULL DEFAULT '[]',
        consecutive_errors INTEGER NOT NULL DEFAULT 0,
        consecutive_not_found INTEGER NOT NULL DEFAULT 0,
        last_error TEXT,
        last_checked_at INTEGER,
        next_check_at INTEGER,
        last_triggered_at INTEGER,
        created_by_aad_id TEXT,
        created_at INTEGER NOT NULL,
        updated_at INTEGER NOT NULL,
        UNIQUE(conversation_id, kind, target_key)
      );
      CREATE INDEX IF NOT EXISTS idx_workflow_monitors_due
        ON workflow_monitors(status, next_check_at);
      CREATE INDEX IF NOT EXISTS idx_workflow_monitors_conv
        ON workflow_monitors(conversation_id);
    `);
  },
});

MIGRATIONS.push({
  version: 109,
  description: 'conversations: per-chat/channel model, reasoning_effort, and context_tier overrides',
  up: db => {
    const columns = db.pragma('table_info(conversations)') as Array<{ name: string }>;
    for (const name of ['model', 'reasoning_effort', 'context_tier']) {
      if (!columns.some(column => column.name === name)) {
        db.exec(`ALTER TABLE conversations ADD COLUMN ${name} TEXT`);
      }
    }
  },
});

MIGRATIONS.push({
  version: 110,
  description: 'conversations: first-mention guardrail setup review state, backfilling existing conversations as reviewed',
  up: db => {
    const columns = db.pragma('table_info(conversations)') as Array<{ name: string }>;
    if (!columns.some(column => column.name === 'guardrail_review_state')) {
      db.exec(`
        ALTER TABLE conversations
          ADD COLUMN guardrail_review_state TEXT NOT NULL DEFAULT 'pending'
          CHECK (guardrail_review_state IN ('pending', 'applied', 'ignored', 'not_required'));
      `);
      // Backfill all pre-upgrade conversations so upgrading never locks out active chats/channels.
      db.exec(`UPDATE conversations SET guardrail_review_state = 'not_required';`);
    }
    if (!columns.some(column => column.name === 'guardrail_review_card_json')) {
      db.exec('ALTER TABLE conversations ADD COLUMN guardrail_review_card_json TEXT;');
    }
  },
});

MIGRATIONS.push({
  version: 111,
  description: 'Add feedback_subscriptions table for durable GitHub feedback follow-up notifications',
  up: db => {
    db.exec(`
      CREATE TABLE IF NOT EXISTS feedback_subscriptions (
        id TEXT PRIMARY KEY,
        bot_app_id TEXT NOT NULL,
        owner_aad_id TEXT NOT NULL,
        requester_aad_id TEXT NOT NULL,
        github_login TEXT NOT NULL,
        repo TEXT NOT NULL,
        issue_number INTEGER NOT NULL,
        issue_url TEXT NOT NULL,
        origin_conversation_id TEXT NOT NULL,
        delivery_conversation_id TEXT NOT NULL,
        source_scope_id TEXT,
        conversation_kind TEXT NOT NULL CHECK (conversation_kind IN ('personal', 'groupChat', 'channel', 'unknown')),
        created_card_message_id TEXT,
        status TEXT NOT NULL DEFAULT 'active' CHECK (status IN ('active', 'paused', 'muted', 'completed', 'expired', 'error')),
        pause_reason TEXT,
        health TEXT NOT NULL DEFAULT 'ok' CHECK (health IN ('ok', 'rate_limited', 'auth_error', 'error')),
        last_etag TEXT,
        last_seen_comment_id INTEGER NOT NULL DEFAULT 0,
        last_state TEXT,
        last_state_reason TEXT,
        linked_merged_pr_json TEXT,
        delivered_keys_json TEXT NOT NULL DEFAULT '[]',
        excerpts_json TEXT NOT NULL DEFAULT '{}',
        consecutive_errors INTEGER NOT NULL DEFAULT 0,
        consecutive_not_found INTEGER NOT NULL DEFAULT 0,
        last_error TEXT,
        last_checked_at INTEGER,
        next_check_at INTEGER,
        last_activity_at INTEGER NOT NULL,
        created_at INTEGER NOT NULL,
        updated_at INTEGER NOT NULL,
        expires_at INTEGER NOT NULL,
        UNIQUE(bot_app_id, repo, issue_number, origin_conversation_id)
      );
      CREATE INDEX IF NOT EXISTS idx_feedback_subscriptions_due
        ON feedback_subscriptions(status, next_check_at);
      CREATE INDEX IF NOT EXISTS idx_feedback_subscriptions_conv
        ON feedback_subscriptions(origin_conversation_id);
    `);
  },
});

MIGRATIONS.push({
  version: 112,
  description: 'conversations: per-chat/channel/thread main-agent task card overrides',
  up: db => {
    const columns = db.pragma('table_info(conversations)') as Array<{ name: string }>;
    if (!columns.some(column => column.name === 'main_agent_tracker_enabled')) {
      db.exec('ALTER TABLE conversations ADD COLUMN main_agent_tracker_enabled INTEGER');
    }
    if (!columns.some(column => column.name === 'main_agent_tracker_visibility')) {
      db.exec('ALTER TABLE conversations ADD COLUMN main_agent_tracker_visibility TEXT');
    }
  },
});

MIGRATIONS.push({
  version: 113,
  description: 'peer invitation sponsorship ledger and turn telemetry audit columns (#613)',
  up: db => {
    db.exec(`
      CREATE TABLE IF NOT EXISTS peer_invitations (
        id                       TEXT PRIMARY KEY,
        origin_event_id          TEXT NOT NULL,
        initiating_owner_aad_id  TEXT NOT NULL,
        local_bot_id             TEXT NOT NULL,
        target_bot_id            TEXT NOT NULL,
        conversation_id          TEXT NOT NULL,
        client_message_id        TEXT NOT NULL,
        teams_message_id         TEXT,
        outbound_peer_message_id TEXT UNIQUE,
        peer_request_id          TEXT,
        context_id               TEXT,
        status                   TEXT NOT NULL CHECK (status IN ('pending', 'accepted', 'claimed', 'failed')),
        created_at               INTEGER NOT NULL,
        accepted_at              INTEGER,
        expires_at               INTEGER NOT NULL,
        claimed_reply_message_id TEXT,
        claimed_event_id         TEXT,
        claimed_at               INTEGER,
        UNIQUE(origin_event_id, target_bot_id),
        UNIQUE(client_message_id, target_bot_id)
      );
      CREATE INDEX IF NOT EXISTS idx_peer_invitations_pending
        ON peer_invitations(target_bot_id, status, expires_at);
      CREATE INDEX IF NOT EXISTS idx_peer_invitations_outbound_msg
        ON peer_invitations(outbound_peer_message_id);
    `);
    const telemetryCols = db.pragma('table_info(user_telemetry)') as Array<{ name: string }>;
    if (!telemetryCols.some(col => col.name === 'actual_sender_id')) {
      db.exec('ALTER TABLE user_telemetry ADD COLUMN actual_sender_id TEXT;');
    }
    if (!telemetryCols.some(col => col.name === 'invitation_id')) {
      db.exec('ALTER TABLE user_telemetry ADD COLUMN invitation_id TEXT;');
    }
  },
});

MIGRATIONS.push({
  version: 114,
  description: 'per-conversation built-in MCP tool selections',
  up: db => {
    db.exec('ALTER TABLE conversations ADD COLUMN enabled_builtin_mcp_tools_json TEXT;');
  },
});

MIGRATIONS.push({
  version: 115,
  description: 'Shared activity and review indexes, daily audit watermark and reports',
  up: db => {
    db.exec(`
      CREATE INDEX IF NOT EXISTS idx_events_message_check_ts
        ON events(ts)
        WHERE kind = 'messageCheck';
      CREATE INDEX IF NOT EXISTS idx_bot_messages_sent_at
        ON bot_messages(sent_at);
      CREATE TABLE IF NOT EXISTS rai_digest_state (
        id INTEGER PRIMARY KEY CHECK (id = 1),
        last_sent_date TEXT NOT NULL,
        last_sent_at INTEGER NOT NULL,
        last_window_end_ts INTEGER NOT NULL
      );
      CREATE TABLE IF NOT EXISTS activity_audit_reports (
        id TEXT PRIMARY KEY,
        window_start_ts INTEGER NOT NULL,
        window_end_ts INTEGER NOT NULL,
        created_at INTEGER NOT NULL,
        trigger TEXT NOT NULL CHECK (trigger IN ('scheduled', 'manual')),
        model TEXT,
        active_conversations INTEGER NOT NULL,
        reply_count INTEGER NOT NULL,
        risk_count INTEGER NOT NULL,
        presend_failure_count INTEGER NOT NULL,
        report_json TEXT NOT NULL,
        delivered_message_id TEXT
      );
      CREATE INDEX IF NOT EXISTS idx_activity_audit_reports_created
        ON activity_audit_reports(created_at DESC);
    `);
  },
});

MIGRATIONS.push({
  version: 116,
  description: 'pending_session_models: save the first session model choice per conversation or thread',
  up: db => {
    db.exec(`
      CREATE TABLE IF NOT EXISTS pending_session_models (
        conversation_id TEXT PRIMARY KEY,
        model TEXT,
        reasoning_effort TEXT,
        context_tier TEXT,
        updated_at INTEGER NOT NULL
      );
    `);
  },
});

MIGRATIONS.push({
  version: 117,
  description: 'conversations.copilot_connectors_enabled: nullable per-chat override for GitHub Copilot Connectors (NULL = default: Owner 1:1 on, shared/non-owner off; 1 = on; 0 = off)',
  up: db => {
    const columns = db.prepare('PRAGMA table_info(conversations)').all() as Array<{ name: string }>;
    if (!columns.some(column => column.name === 'copilot_connectors_enabled')) {
      db.exec('ALTER TABLE conversations ADD COLUMN copilot_connectors_enabled INTEGER;');
    }
  },
});

MIGRATIONS.push({
  version: 118,
  description: 'conversations: one-time Owner 1:1 opt-in setup card state, backfilling existing conversations as not_required',
  up: db => {
    const columns = db.prepare('PRAGMA table_info(conversations)').all() as Array<{ name: string }>;
    if (!columns.some(column => column.name === 'owner_personal_setup_state')) {
      db.exec(`
        ALTER TABLE conversations
          ADD COLUMN owner_personal_setup_state TEXT NOT NULL DEFAULT 'pending'
          CHECK (owner_personal_setup_state IN ('pending', 'applied', 'ignored', 'not_required'));
      `);
      // Backfill all pre-upgrade rows so upgrading never prompts existing Owner 1:1 chats.
      db.exec(`UPDATE conversations SET owner_personal_setup_state = 'not_required';`);
    }
    if (!columns.some(column => column.name === 'owner_personal_setup_card_json')) {
      db.exec('ALTER TABLE conversations ADD COLUMN owner_personal_setup_card_json TEXT;');
    }
  },
});

// Migration v119: per-chat / per-channel persistent agent_mode override.
// NULL inherits the bot-wide main agent default; explicit values are restricted
// to 'interactive', 'autopilot', or 'plan' (never 'shell').
MIGRATIONS.push({
  version: 119,
  description: 'per-chat/channel persistent agent_mode override on conversations',
  up: (db) => {
    const columns = db.pragma('table_info(conversations)') as Array<{ name: string }>;
    if (!columns.some(column => column.name === 'agent_mode')) {
      db.exec(`
        ALTER TABLE conversations
          ADD COLUMN agent_mode TEXT
          CHECK (agent_mode IS NULL OR agent_mode IN ('interactive', 'autopilot', 'plan'));
      `);
    }
  },
});

MIGRATIONS.push({
  version: 120,
  description: 'bot_progression and bot_xp_events tables for bot level, rank and daily XP caps',
  up: (db) => {
    db.exec(`
      CREATE TABLE IF NOT EXISTS bot_progression (
        id                     INTEGER PRIMARY KEY CHECK (id = 1),
        base_xp                INTEGER NOT NULL DEFAULT 0 CHECK (base_xp >= 0),
        last_celebrated_level  INTEGER NOT NULL DEFAULT 0 CHECK (last_celebrated_level >= 0),
        backfill_version       INTEGER NOT NULL DEFAULT 0 CHECK (backfill_version >= 0),
        updated_at             INTEGER NOT NULL
      );
      CREATE TABLE IF NOT EXISTS bot_xp_events (
        event_id   TEXT PRIMARY KEY,
        day_utc    TEXT NOT NULL,
        space      TEXT NOT NULL CHECK (space IN ('personal', 'groupChat', 'channel', 'peer')),
        actor_key  TEXT NOT NULL,
        xp         INTEGER NOT NULL CHECK (xp > 0),
        ts         INTEGER NOT NULL
      );
      CREATE INDEX IF NOT EXISTS idx_bot_xp_events_day ON bot_xp_events(day_utc);
      CREATE INDEX IF NOT EXISTS idx_bot_xp_events_day_actor ON bot_xp_events(day_utc, actor_key);
    `);
  },
});

const migrationIdentities = new Map<number, { description: string; hash: string }>();
const modulePath = fileURLToPath(import.meta.url);
// Source-mode development and shipped JavaScript use identical TS-source hashes.
// The compiler is a development-only dependency, never loaded by a built client.
const migrationHashes: unknown = modulePath.endsWith('.ts')
  ? (createRequire(import.meta.url)('../scripts/migration-hashes.cjs') as {
    migrationHashes(source: string): unknown;
  }).migrationHashes(readFileSync(modulePath, 'utf8'))
  : JSON.parse(readFileSync(resolve(dirname(modulePath), 'db-migration-hashes.json'), 'utf8'));
if (!migrationHashes || typeof migrationHashes !== 'object') {
  throw new Error('Missing migration source fingerprints; rebuild twin-main.');
}
for (const migration of MIGRATIONS) {
  const previous = migrationIdentities.get(migration.version);
  if (previous) {
    throw new Error(`Duplicate migration v${migration.version}: "${previous.description}" and "${migration.description}". Renumber the new migration above the current schema version.`);
  }
  const hash = (migrationHashes as Record<string, unknown>)[migration.version];
  if (typeof hash !== 'string' || !/^[a-f0-9]{64}$/.test(hash)) {
    throw new Error(`Missing source fingerprint for migration v${migration.version}; rebuild twin-main.`);
  }
  migrationIdentities.set(migration.version, {
    description: migration.description,
    hash,
  });
}

export const SCHEMA_VERSION = MIGRATIONS[MIGRATIONS.length - 1]!.version;

export function openDb(dbPath: string): DatabaseInstance {
  mkdirSync(dirname(dbPath), { recursive: true });
  const db = new Database(dbPath);
  db.pragma('journal_mode = WAL');
  db.pragma('synchronous = NORMAL');
  db.pragma('foreign_keys = ON');
  return db;
}

/**
 * Open a db read-only without mutating it (no journal-mode change, no -wal/-shm
 * creation). Used as a backup *source* during import so we never write to the
 * folder being migrated from. `fileMustExist` so a typo'd path fails loudly.
 */
export function openDbReadonly(dbPath: string): DatabaseInstance {
  return new Database(dbPath, { readonly: true, fileMustExist: true });
}

export interface MigrationResult {
  fromVersion: number;
  toVersion: number;
  applied: number[];
}

function assertCollaborationColumns(db: DatabaseInstance): void {
  const columns = db.pragma('table_info(conversations)') as Array<{ name: string }>;
  const absent = ['collaboration_peer_id', 'collaboration_parent_id']
    .filter(name => !columns.some(column => column.name === name));
  if (absent.length) {
    throw new Error(`db schema incomplete: missing conversations columns ${absent.join(', ')} (migrations v75/v97). Preserve this database and request a reviewed schema repair.`);
  }
}

/**
 * Apply every migration newer than the db's `user_version`.
 *
 * `toVersion` stops after that migration. Production always migrates to the
 * head; tests use it to exercise ONE migration against a db rewound to the
 * version before it, without replaying everything that landed later.
 */
export function migrate(db: DatabaseInstance, toVersion?: number): MigrationResult {
  const fromVersion = db.pragma('user_version', { simple: true }) as number;
  const applied: number[] = [];
  if (fromVersion >= 97) assertCollaborationColumns(db);
  // These stamps were used only by unpublished workspace prototypes. Keep
  // their conversion outside normal startup; do not infer access provenance.
  if (fromVersion >= 66 && fromVersion <= 70 && !MIGRATIONS.some(m => m.version === fromVersion)) {
    throw Object.assign(new Error(
      'Unreleased workspace prototype database: normal upgrade is not supported. '
      + 'Preserve the original and obtain a reviewed offline conversion of a copy before upgrading. '
      + 'No migration changes were made.'
    ), { code: 'WORKSPACE_PROTOTYPE_CONVERSION_REQUIRED' });
  }
  if (db.prepare(`SELECT 1 FROM pragma_table_info('user_telemetry')
    WHERE name IN ('owner_id','receiver_owner_id') LIMIT 1`).get()) {
    throw Object.assign(new Error(
      'Unreleased Owner-based credit telemetry is not compatible with identity accounting. '
      + 'Preserve the original and obtain a reviewed offline conversion of a copy. No migration changes were made.'
    ), { code: 'CREDIT_TELEMETRY_SCHEMA_UNSUPPORTED' });
  }
  const hasLedger = db.prepare("SELECT 1 FROM sqlite_master WHERE type='table' AND name='schema_migrations'").get();
  if (!hasLedger) {
    db.transaction(() => {
      // Bootstrap before applying pending migrations so even pre-v105 upgrades
      // record each successful transaction. Legacy identities are only assumed.
      ledgerMigration.up(db);
      const backfill = db.prepare('INSERT INTO schema_migrations (version, description, hash, applied_at, backfilled) VALUES (?, ?, ?, ?, 1)');
      for (const [version, identity] of migrationIdentities) {
        if (version <= fromVersion) backfill.run(version, identity.description, identity.hash, Date.now());
      }
    })();
  }
  const recorded = new Map((db.prepare('SELECT version, description, hash FROM schema_migrations').all() as Array<{
    version: number; description: string; hash: string;
  }>).map(row => [row.version, row]));
  for (const [version, identity] of migrationIdentities) {
    const row = recorded.get(version);
    if (row && (row.description !== identity.description || row.hash !== identity.hash)) {
      throw new Error(`Migration collision at v${version}: recorded "${row.description}" (${row.hash}), code "${identity.description}" (${identity.hash}). Preserve the database, restore the original migration and renumber the new migration above ${Math.max(fromVersion, SCHEMA_VERSION)}.`);
    }
    if (!row && version <= fromVersion) {
      throw new Error(`Missing migration ledger entry at v${version} ("${identity.description}") below user_version=${fromVersion}. Preserve the database and renumber the missing migration above ${Math.max(fromVersion, SCHEMA_VERSION)}; do not silently backfill an existing ledger.`);
    }
  }
  const record = db.prepare('INSERT INTO schema_migrations (version, description, hash, applied_at) VALUES (?, ?, ?, ?) ON CONFLICT(version) DO NOTHING');
  for (const m of MIGRATIONS) {
    if (m.version <= fromVersion) continue;
    if (toVersion !== undefined && m.version > toVersion) break;
    db.transaction(() => {
      m.up(db);
      const identity = migrationIdentities.get(m.version)!;
      record.run(m.version, identity.description, identity.hash, Date.now());
      db.pragma(`user_version = ${m.version}`);
    })();
    applied.push(m.version);
  }

  const conversationCols = db.prepare('PRAGMA table_info(conversations)').all() as { name: string }[];
  if ((toVersion === undefined || toVersion >= 71)
    && !conversationCols.some((c) => c.name === 'channel_workspace_enabled')) {
    const at = db.pragma('user_version', { simple: true });
    throw new Error(`db schema incomplete after migrate (user_version=${at}): missing column conversations.channel_workspace_enabled — created by migration v71. Check for a migration-number collision before continuing.`);
  }

  if (toVersion === undefined || toVersion >= 75) {
    assertCollaborationColumns(db);
  }

  if ((toVersion === undefined || toVersion >= 77)
    && !conversationCols.some(column => column.name === 'channel_memory_enabled')) {
    throw new Error('db schema incomplete: missing conversations.channel_memory_enabled (migration v77).');
  }
  if ((toVersion === undefined || toVersion >= 99) && !db.prepare(
    "SELECT 1 FROM pragma_table_info('channel_memory_topic_revisions') WHERE name='owner_sequence'").get()) {
    throw new Error('db schema incomplete: missing channel_memory_topic_revisions.owner_sequence (migration v99).');
  }
  if (toVersion === undefined || toVersion >= 95) {
    const deliveryCols = db.prepare('PRAGMA table_info(provider_deliveries)').all() as { name: string }[];
    const required = ['id', 'bot_app_id', 'provider_id', 'operation_key', 'action', 'destination_id',
      'request_hash', 'request_json', 'source_event_id', 'state', 'message_ref', 'message_id',
      'revision', 'message_revision', 'reason_code', 'created_at'];
    const absent = required.filter(name => !deliveryCols.some(column => column.name === name));
    if (absent.length) {
      throw new Error(`db schema incomplete: missing provider_deliveries columns ${absent.join(', ')} (migration v95). Check for a migration-number collision before continuing.`);
    }
  }
  return { fromVersion, toVersion: SCHEMA_VERSION, applied };
}

// One-time helper used by migration v7. Parses agents/main/default.md
// frontmatter and returns the legacy allowedSubAgents array (or null if
// the file / field is missing). Kept local so the migration doesn't
// take a hard dependency on the agent-files module (which has wider
// schemas + Zod validation that may evolve independently).
function readMainAgentAllowedSubAgents(): string[] | null {
  try {
    const here = dirname(fileURLToPath(import.meta.url));
    // Works for both src/db.ts (tsx) and dist/db.js: parent-of-parent is
    // the twin-main package root; agents/ is a sibling of src/ and dist/.
    const filePath = resolve(here, '..', 'agents', 'main', 'default.md');
    if (!existsSync(filePath)) return null;
    const raw = readFileSync(filePath, 'utf8');
    const m = raw.match(/^---\r?\n([\s\S]*?)\r?\n---\r?\n?/);
    if (!m) return null;
    const fm = yaml.load(m[1]);
    if (fm && typeof fm === 'object' && !Array.isArray(fm)) {
      const v = (fm as Record<string, unknown>).allowedSubAgents;
      if (Array.isArray(v) && v.every((x) => typeof x === 'string')) {
        return v as string[];
      }
    }
    return null;
  } catch {
    return null;
  }
}
