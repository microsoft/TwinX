// Copyright (c) Microsoft Corporation.
// Licensed under the MIT License.

// schedules table — cron-fired triggers, with optional gating script.
//
// The runner column governs WHERE the script executes:
//   - 'local'         child_process on this laptop
//   - 'subAgent:<id>' (future) dispatch via the registered sub-agent's MCP
//                     transport. Schema present, behavior not yet implemented.

import type { Database } from 'better-sqlite3';
import { randomUUID } from 'node:crypto';
import {
  channelScopeId,
  isChannelScopeId,
  isPendingChannelThread,
  isPersonalChatScopeId,
} from '../repo/conversations.js';
import { getLogger } from '../log.js';
import { computeNext } from './scanner.js';
import { ToolCallerSchema, type ToolCaller } from '../agent/external-tool-gate.js';
import { ScheduleAuthorizationSource, scheduleAuthorizationTaskVersion } from './authorization.js';

const scheduleLog = getLogger('schedules');

export const newScheduleId = (): string => `sch.${randomUUID()}`;
export const scheduleCoalesceKey = (scheduleId: string): string => `schedule:${scheduleId}`;

/** Opt-in latest-successor coalescing only applies to scriptless schedules bound
 *  to an existing conversation (never channel roots, provisional threads, new_post,
 *  or chat new_thread). */
export function isScheduleConfigCoalesceEligible(input: {
  conversationId: string;
  conversationKind?: string;
  postMode?: SchedulePostMode;
  script?: string | null;
}): boolean {
  if ((input.postMode ?? 'default') !== 'default') return false;
  if (input.script && input.script.trim().length > 0) return false;
  if (isChannelScopeId(input.conversationId, input.conversationKind)) return false;
  if (isPendingChannelThread(input.conversationId)) return false;
  return true;
}

export type ScheduleStatus =
  | 'fired'
  | 'skipped_no_output'
  | 'skipped_failed'
  | 'error'
  | null;

/** Where a fire lands.
 *  - 'default'  : dispatch into the bound conversation_id as-is (1:1, group,
 *                 or reply into a specific channel thread).
 *  - 'new_post' : for a channel, dispatch into the channel-scope (bare
 *                 `…@thread.tacv2`) id so each fire is a brand-new post.
 *  - 'new_thread': for a chat main, create a fresh bound child before dispatch. */
export type SchedulePostMode = 'default' | 'new_post' | 'new_thread';

export interface ScheduleRow {
  id: string;
  conversationId: string;
  agentId: string | null;
  displayName: string | null;
  cron: string;
  prompt: string;
  intentId: string | null;
  postMode: SchedulePostMode;
  toolCaller: ToolCaller | null;
  authorizationSource: ScheduleAuthorizationSource | null;

  script: string | null;
  scriptRunner: string;
  scriptCwd: string | null;
  scriptShell: string;
  scriptTimeoutMs: number;
  skipIfEmpty: 0 | 1;
  skipIfFailed: 0 | 1;
  coalesceLatest: 0 | 1;

  enabled: 0 | 1;
  lastFiredAt: number | null;
  nextFireAt: number | null;
  lastStatus: ScheduleStatus;
  lastOutput: string | null;
  lastError: string | null;

  createdAt: number;
  updatedAt: number;
}

export interface ScheduleUpsertInput {
  id?: string;
  conversationId: string;
  agentId?: string;
  displayName?: string;
  cron: string;
  prompt: string;
  postMode?: SchedulePostMode;
  toolCaller?: ToolCaller | null;
  authorizationSource?: ScheduleAuthorizationSource | null;

  script?: string;
  scriptRunner?: string;
  scriptCwd?: string;
  scriptShell?: string;
  scriptTimeoutMs?: number;
  skipIfEmpty?: boolean;
  skipIfFailed?: boolean;
  coalesceLatest?: boolean;

  enabled?: boolean;
  nextFireAt?: number;
}

export interface ScheduleOccurrenceRow {
  id: string;
  scheduleId: string | null;
  channelScopeId: string | null;
  threadId: string | null;
  createdAt: number;
}

const SELECT_COLUMNS = `
  id, conversation_id as conversationId, agent_id as agentId,
  display_name as displayName, cron, prompt, intent_id as intentId,
  post_mode as postMode, tool_caller_json as toolCallerJson, authorization_source_json as authorizationSourceJson,
  script, script_runner as scriptRunner, script_cwd as scriptCwd,
  script_shell as scriptShell, script_timeout_ms as scriptTimeoutMs,
  skip_if_empty as skipIfEmpty, skip_if_failed as skipIfFailed,
  coalesce_latest as coalesceLatest,
  enabled, last_fired_at as lastFiredAt, next_fire_at as nextFireAt,
  last_status as lastStatus, last_output as lastOutput, last_error as lastError,
  created_at as createdAt, updated_at as updatedAt
`;

const SELECT_COLUMNS_LEGACY = SELECT_COLUMNS.replace(
  'coalesce_latest as coalesceLatest,',
  '0 as coalesceLatest,',
);

type StoredScheduleRow = Omit<ScheduleRow, 'toolCaller' | 'authorizationSource'>
  & { toolCallerJson: string | null; authorizationSourceJson: string | null };
function readSchedule({ toolCallerJson, authorizationSourceJson, ...row }: StoredScheduleRow): ScheduleRow {
  return { ...row, toolCaller: toolCallerJson === null ? null : ToolCallerSchema.parse(JSON.parse(toolCallerJson)),
    authorizationSource: authorizationSourceJson === null ? null : ScheduleAuthorizationSource.parse(JSON.parse(authorizationSourceJson)) };
}

export class SchedulesRepo {
  private coalesceColumnReady = false;
  constructor(private readonly db: Database) {}

  private hasCoalesceColumn(): boolean {
    if (this.coalesceColumnReady) return true;
    const found = !!this.db
      .prepare("SELECT 1 FROM pragma_table_info('schedules') WHERE name = 'coalesce_latest'")
      .get();
    if (found) this.coalesceColumnReady = true;
    return found;
  }

  private selectColumns(): string {
    return this.hasCoalesceColumn() ? SELECT_COLUMNS : SELECT_COLUMNS_LEGACY;
  }

  insert(input: ScheduleUpsertInput): ScheduleRow {
    if (isPersonalChatScopeId(input.conversationId)) throw new Error('Schedule must target a personal session, not Chat settings.');
    const id = input.id ?? newScheduleId();
    const now = Date.now();
    const hasCoalesce = this.hasCoalesceColumn();
    if (hasCoalesce) {
      this.db
        .prepare(
          `INSERT INTO schedules (
              id, conversation_id, agent_id, display_name, cron, prompt, post_mode,
              script, script_runner, script_cwd, script_shell, script_timeout_ms,
              skip_if_empty, skip_if_failed, coalesce_latest, enabled, next_fire_at, created_at, updated_at, tool_caller_json, authorization_source_json)
           VALUES (?, ?, ?, ?, ?, ?, ?, ?, ?, ?, ?, ?, ?, ?, ?, ?, ?, ?, ?, ?, ?)`,
        )
        .run(
          id,
          input.conversationId,
          input.agentId ?? null,
          input.displayName ?? null,
          input.cron,
          input.prompt,
          input.postMode ?? 'default',
          input.script ?? null,
          input.scriptRunner ?? 'local',
          input.scriptCwd ?? null,
          input.scriptShell ?? 'pwsh',
          input.scriptTimeoutMs ?? 30_000,
          input.skipIfEmpty === false ? 0 : 1,
          input.skipIfFailed === false ? 0 : 1,
          input.coalesceLatest === true ? 1 : 0,
          input.enabled === false ? 0 : 1,
          input.nextFireAt ?? null,
          now,
          now,
          input.toolCaller ? JSON.stringify(ToolCallerSchema.parse(input.toolCaller)) : null,
          input.authorizationSource ? JSON.stringify(ScheduleAuthorizationSource.parse(input.authorizationSource)) : null,
        );
    } else {
      if (input.coalesceLatest === true) {
        throw new Error('schedules.coalesce_latest column requires database migration 104.');
      }
      this.db
        .prepare(
          `INSERT INTO schedules (
              id, conversation_id, agent_id, display_name, cron, prompt, post_mode,
              script, script_runner, script_cwd, script_shell, script_timeout_ms,
              skip_if_empty, skip_if_failed, enabled, next_fire_at, created_at, updated_at, tool_caller_json, authorization_source_json)
           VALUES (?, ?, ?, ?, ?, ?, ?, ?, ?, ?, ?, ?, ?, ?, ?, ?, ?, ?, ?, ?)`,
        )
        .run(
          id,
          input.conversationId,
          input.agentId ?? null,
          input.displayName ?? null,
          input.cron,
          input.prompt,
          input.postMode ?? 'default',
          input.script ?? null,
          input.scriptRunner ?? 'local',
          input.scriptCwd ?? null,
          input.scriptShell ?? 'pwsh',
          input.scriptTimeoutMs ?? 30_000,
          input.skipIfEmpty === false ? 0 : 1,
          input.skipIfFailed === false ? 0 : 1,
          input.enabled === false ? 0 : 1,
          input.nextFireAt ?? null,
          now,
          now,
          input.toolCaller ? JSON.stringify(ToolCallerSchema.parse(input.toolCaller)) : null,
          input.authorizationSource ? JSON.stringify(ScheduleAuthorizationSource.parse(input.authorizationSource)) : null,
        );
    }
    return this.get(id)!;
  }

  update(id: string, patch: Partial<ScheduleUpsertInput>): ScheduleRow {
    if (patch.conversationId && isPersonalChatScopeId(patch.conversationId)) throw new Error('Schedule must target a personal session, not Chat settings.');
    const existing = this.get(id);
    if (!existing) throw new Error(`schedule ${id} not found`);
    const now = Date.now();
    const merged = {
      conversationId: patch.conversationId ?? existing.conversationId,
      agentId: patch.agentId ?? existing.agentId,
      displayName: patch.displayName ?? existing.displayName,
      cron: patch.cron ?? existing.cron,
      prompt: patch.prompt ?? existing.prompt,
      postMode: patch.postMode ?? existing.postMode,
      script: patch.script !== undefined ? patch.script : existing.script,
      scriptRunner: patch.scriptRunner ?? existing.scriptRunner,
      scriptCwd: patch.scriptCwd !== undefined ? patch.scriptCwd : existing.scriptCwd,
      scriptShell: patch.scriptShell ?? existing.scriptShell,
      scriptTimeoutMs: patch.scriptTimeoutMs ?? existing.scriptTimeoutMs,
      skipIfEmpty: patch.skipIfEmpty === false ? 0 : patch.skipIfEmpty === true ? 1 : existing.skipIfEmpty,
      skipIfFailed: patch.skipIfFailed === false ? 0 : patch.skipIfFailed === true ? 1 : existing.skipIfFailed,
      coalesceLatest: patch.coalesceLatest === true ? 1 : patch.coalesceLatest === false ? 0 : existing.coalesceLatest,
      enabled: patch.enabled === false ? 0 : patch.enabled === true ? 1 : existing.enabled,
      nextFireAt: patch.nextFireAt ?? existing.nextFireAt,
      toolCaller: patch.toolCaller === undefined ? existing.toolCaller : patch.toolCaller,
      authorizationSource: patch.authorizationSource === undefined ? existing.authorizationSource : patch.authorizationSource,
    };
    if (patch.authorizationSource === undefined && merged.authorizationSource !== null) {
      const nextTaskVersion = scheduleAuthorizationTaskVersion({ id, ...merged });
      if (nextTaskVersion !== scheduleAuthorizationTaskVersion(existing)
        || merged.authorizationSource.taskVersion !== nextTaskVersion) {
        merged.authorizationSource = null;
      }
    }
    // Re-enabling resumes the cron timeline; it does not catch up disabled time.
    if (existing.enabled === 0 && merged.enabled === 1) {
      merged.nextFireAt = computeNext(merged.cron, now);
    }
    if (this.hasCoalesceColumn()) {
      this.db
        .prepare(
          `UPDATE schedules
              SET conversation_id = ?, agent_id = ?, display_name = ?, cron = ?, prompt = ?,
                  post_mode = ?,
                  script = ?, script_runner = ?, script_cwd = ?, script_shell = ?,
                  script_timeout_ms = ?, skip_if_empty = ?, skip_if_failed = ?,
                  coalesce_latest = ?, enabled = ?, next_fire_at = ?, updated_at = ?, tool_caller_json = ?, authorization_source_json = ?
            WHERE id = ?`,
        )
        .run(
          merged.conversationId,
          merged.agentId,
          merged.displayName,
          merged.cron,
          merged.prompt,
          merged.postMode,
          merged.script,
          merged.scriptRunner,
          merged.scriptCwd,
          merged.scriptShell,
          merged.scriptTimeoutMs,
          merged.skipIfEmpty,
          merged.skipIfFailed,
          merged.coalesceLatest,
          merged.enabled,
          merged.nextFireAt,
          now,
          merged.toolCaller ? JSON.stringify(ToolCallerSchema.parse(merged.toolCaller)) : null,
          merged.authorizationSource ? JSON.stringify(ScheduleAuthorizationSource.parse(merged.authorizationSource)) : null,
          id,
        );
    } else {
      if (patch.coalesceLatest === true) {
        throw new Error('schedules.coalesce_latest column requires database migration 104.');
      }
      this.db
        .prepare(
          `UPDATE schedules
              SET conversation_id = ?, agent_id = ?, display_name = ?, cron = ?, prompt = ?,
                  post_mode = ?,
                  script = ?, script_runner = ?, script_cwd = ?, script_shell = ?,
                  script_timeout_ms = ?, skip_if_empty = ?, skip_if_failed = ?,
                  enabled = ?, next_fire_at = ?, updated_at = ?, tool_caller_json = ?, authorization_source_json = ?
            WHERE id = ?`,
        )
        .run(
          merged.conversationId,
          merged.agentId,
          merged.displayName,
          merged.cron,
          merged.prompt,
          merged.postMode,
          merged.script,
          merged.scriptRunner,
          merged.scriptCwd,
          merged.scriptShell,
          merged.scriptTimeoutMs,
          merged.skipIfEmpty,
          merged.skipIfFailed,
          merged.enabled,
          merged.nextFireAt,
          now,
          merged.toolCaller ? JSON.stringify(ToolCallerSchema.parse(merged.toolCaller)) : null,
          merged.authorizationSource ? JSON.stringify(ScheduleAuthorizationSource.parse(merged.authorizationSource)) : null,
          id,
        );
    }
    return this.get(id)!;
  }

  get(id: string): ScheduleRow | null {
    const row = this.db.prepare(`SELECT ${this.selectColumns()} FROM schedules WHERE id = ?`).get(id) as
      | StoredScheduleRow
      | undefined;
    return row ? readSchedule(row) : null;
  }

  list(): ScheduleRow[] {
    const rows = this.db
      .prepare(`SELECT ${this.selectColumns()} FROM schedules ORDER BY enabled DESC, next_fire_at ASC NULLS LAST`)
      .all() as StoredScheduleRow[];
    return rows.map(readSchedule);
  }

  hasAuthorizationSource(conversationId: string): boolean {
    return !!this.db.prepare(`SELECT 1 FROM schedules s JOIN events e
      ON e.id = json_extract(s.authorization_source_json, '$.eventId')
      WHERE e.conversation_id = ? LIMIT 1`).get(conversationId);
  }

  /** Rows due to fire: enabled=1 AND next_fire_at <= cutoff. */
  due(cutoff: number): ScheduleRow[] {
    const rows = this.db
      .prepare(`SELECT ${this.selectColumns()} FROM schedules WHERE enabled = 1 AND next_fire_at <= ? ORDER BY next_fire_at ASC`)
      .all(cutoff) as StoredScheduleRow[];
    return rows.map(readSchedule);
  }

  delete(id: string): void {
    this.db.prepare(`DELETE FROM schedules WHERE id = ?`).run(id);
  }

  recordFire(
    id: string,
    args: {
      firedAt: number;
      nextFireAt: number | null;
      status: ScheduleStatus;
      output?: string;
      error?: string;
    },
  ): void {
    this.db
      .prepare(
        `UPDATE schedules
            SET last_fired_at = ?, next_fire_at = ?,
                last_status = ?, last_output = ?, last_error = ?,
                updated_at = ?
          WHERE id = ?`,
      )
      .run(
        args.firedAt,
        args.nextFireAt,
        args.status,
        args.output !== undefined ? args.output.slice(0, 4096) : null,
        args.error ?? null,
        Date.now(),
        id,
      );
  }

  // ── schedule_occurrences (db v31) ────────────────────────────────────────
  // One row per turn that lands as a BRAND-NEW channel post: created before
  // dispatch with thread_id NULL, bound when its FIRST send opens the post.
  // Scheduled rows carry schedule_id; manual "Publish new post" rows leave it
  // NULL but use the same durable provisional-session mapping.

  /** Record an occurrence, unbound. Idempotent — never clobbers a binding. */
  createOccurrence(id: string, scheduleId: string | null, channelScopeId: string): void {
    const result = this.db
      .prepare(
        `INSERT OR IGNORE INTO schedule_occurrences
           (id, schedule_id, channel_scope_id, thread_id, created_at)
         VALUES (?, ?, ?, NULL, ?)`,
      )
      .run(id, scheduleId, channelScopeId, Date.now());
    if (result.changes > 0) {
      scheduleLog.info('channel_thread.occurrence_created', {
        occurrenceId: id,
        scheduleId,
        channelScopeId,
      });
    }
  }

  getOccurrence(id: string): ScheduleOccurrenceRow | null {
    const row = this.db
      .prepare(
        `SELECT id, schedule_id as scheduleId, channel_scope_id as channelScopeId,
                thread_id as threadId, created_at as createdAt
           FROM schedule_occurrences
          WHERE id = ?`,
      )
      .get(id) as ScheduleOccurrenceRow | undefined;
    return row ?? null;
  }

  findOccurrenceByThread(threadId: string): ScheduleOccurrenceRow | null {
    const row = this.db
      .prepare(
        `SELECT id, schedule_id as scheduleId, channel_scope_id as channelScopeId,
                thread_id as threadId, created_at as createdAt
           FROM schedule_occurrences
          WHERE thread_id = ?
          ORDER BY created_at DESC
          LIMIT 1`,
      )
      .get(threadId) as ScheduleOccurrenceRow | undefined;
    return row ?? null;
  }

  /** The post this occurrence opened; null while unbound OR unknown — a legacy
   *  key then behaves as no occurrence at all. */
  occurrenceThread(id: string): string | null {
    const row = this.db
      .prepare(`SELECT thread_id as threadId FROM schedule_occurrences WHERE id = ?`)
      .get(id) as { threadId: string | null } | undefined;
    return row?.threadId ?? null;
  }

  listOccurrences(channelScopeId: string): ScheduleOccurrenceRow[] {
    return this.db
      .prepare(
        `SELECT id, schedule_id as scheduleId, channel_scope_id as channelScopeId,
                thread_id as threadId, created_at as createdAt
           FROM schedule_occurrences
          WHERE channel_scope_id = ?
          ORDER BY created_at DESC`,
      )
      .all(channelScopeId) as ScheduleOccurrenceRow[];
  }

  /** Bind the occurrence to the post its first send opened; first writer wins,
   *  and an upsert so a send whose pre-dispatch row is missing still binds. */
  bindOccurrence(id: string, threadId: string): void {
    const occurrence = this.getOccurrence(id);
    const threadScopeId = channelScopeId(threadId);
    if (
      occurrence?.channelScopeId &&
      occurrence.channelScopeId !== threadScopeId
    ) {
      scheduleLog.error('channel_thread.invariant_violation', {
        reason: 'occurrence_bind_channel_mismatch',
        occurrenceId: id,
        occurrenceChannelScopeId: occurrence.channelScopeId,
        threadId,
      });
      throw new Error(
        `cannot bind occurrence ${id} from ${occurrence.channelScopeId} to ${threadId}`,
      );
    }
    const result = this.db
      .prepare(`INSERT INTO schedule_occurrences (id, thread_id, created_at) VALUES (?, ?, ?)
                ON CONFLICT(id) DO UPDATE SET thread_id = excluded.thread_id WHERE thread_id IS NULL`)
      .run(id, threadId, Date.now());
    if (result.changes > 0) {
      scheduleLog.info('channel_thread.occurrence_bound', {
        occurrenceId: id,
        channelScopeId: threadScopeId,
        threadId,
      });
    }
  }
}
