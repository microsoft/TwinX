// Copyright (c) Microsoft Corporation.
// Licensed under the MIT License.

// Scoped schedule operations shared by the HTTP and agent-tool adapters.

import { CronExpressionParser } from 'cron-parser';
import { createHash } from 'node:crypto';
import { z } from 'zod';
import {
  isScheduleConfigCoalesceEligible,
  newScheduleId,
  type SchedulesRepo,
  type ScheduleRow,
  type ScheduleUpsertInput,
  type SchedulePostMode,
} from '../schedule/repo.js';
import { scheduleFireTarget } from '../schedule/scanner.js';
import { channelScopeId } from '../teams-channel-id.js';
import {
  scheduleOwnerForScope,
  scheduleScopeContext,
  visibleScheduleScope,
  type ChannelScheduleScope,
  type ScheduleScopeContext,
  type ScheduleConversations,
} from '../schedule/scope.js';
import { getLogger } from '../log.js';
import { toolExecutionSource, type ToolCaller } from '../agent/external-tool-gate.js';
import {
  ScheduleAuthorizationError, scheduleAuthorizationTaskVersion, type ScheduleAuthorizationSource, type ScheduleAuthorizationTask,
} from './authorization.js';

export interface BuildScheduleToolsDeps {
  /** The current conversation. New-post schedules are shared within their
   *  channel; reply schedules remain scoped to their owning post. */
  conversationId: string;
  /** Kind of the scoped conversation. Gates channel and chat delivery controls. */
  conversationKind?: string;
  /** Exact main conversation for a recognized logical chat child. */
  chatParentId?: string | null;
  /** Required for chat-wide schedule visibility; resolved from trusted local conversations. */
  conversations?: ScheduleConversations;
  schedules: SchedulesRepo;
  /** Test-chat workers inspect the base conversation's scopes but must never
   *  mutate production schedules. */
  readOnly?: boolean;
  getToolCaller?: () => ToolCaller | undefined;
  getAuthorizationSource?: (task: ScheduleAuthorizationTask, sourceEventId?: string) => ScheduleAuthorizationSource | null;
  log?: (line: string) => void;
}

export const scheduleScriptGateSchema = z.object({
  script: z.string().optional().describe('Local shell command run before the model; empty string removes the gate'),
  scriptRunner: z.literal('local').optional().describe('Script execution location; only local is supported'),
  scriptCwd: z.string().optional().describe('Script working directory; defaults to the home directory'),
  scriptShell: z.string().min(1).optional().describe('Script shell; defaults to pwsh'),
  scriptTimeoutMs: z.number().int().positive().max(15 * 60 * 1000).optional().describe('Script timeout in milliseconds; default 30000, maximum 900000'),
  skipIfEmpty: z.boolean().optional().describe('Skip the model on empty stdout; defaults to true'),
  skipIfFailed: z.boolean().optional().describe('Skip the model on script failure; defaults to true'),
});

export interface ManageCronScheduleArgs extends z.infer<typeof scheduleScriptGateSchema> {
  action: 'create' | 'list' | 'get' | 'update' | 'disable' | 'enable' | 'delete';
  id?: string;
  cron?: string;
  prompt?: string;
  displayName?: string;
  enabled?: boolean;
  coalesceLatest?: boolean;
  scope?: ChannelScheduleScope | 'all_posts';
  channelPostMode?: 'reply' | 'new_post';
  chatPostMode?: 'current' | 'main' | 'new_thread';
  authorizationSourceEventId?: string;
}

/** Next fire time for a 5-field cron, ms epoch. Throws on an invalid cron. */
function nextFire(cron: string, fromTs: number): number {
  return CronExpressionParser.parse(cron, { currentDate: new Date(fromTs) }).next().getTime();
}

const iso = (ms: number | null): string | null => (ms == null ? null : new Date(ms).toISOString());

/** Compact, scoped view of a schedule row, including its script gate. */
function summarize(row: ScheduleRow, context: ScheduleScopeContext, conversations?: ScheduleConversations) {
  const scope = visibleScheduleScope(context, scheduleFireTarget(row), conversations);
  const firesAsNewPost =
    context.channelId !== null
    && scheduleFireTarget(row) === context.channelId;
  return {
    id: row.id,
    scope,
    conversationId: row.conversationId,
    displayName: row.displayName,
    cron: row.cron,
    prompt: row.prompt,
    enabled: row.enabled === 1,
    channelPostMode: firesAsNewPost ? 'new_post' : 'reply',
    firesAsNewPost,
    ...(context.isChat ? {
      chatPostMode: row.postMode === 'new_thread' ? 'new_thread'
        : row.conversationId === context.chatParentId ? 'main' : 'current',
      firesAsNewThread: row.postMode === 'new_thread',
    } : {}),
    nextFireAt: iso(row.nextFireAt),
    lastFiredAt: iso(row.lastFiredAt),
    lastStatus: row.lastStatus,
    script: row.script,
    scriptRunner: row.scriptRunner,
    scriptCwd: row.scriptCwd,
    scriptShell: row.scriptShell,
    scriptTimeoutMs: row.scriptTimeoutMs,
    skipIfEmpty: row.skipIfEmpty === 1,
    skipIfFailed: row.skipIfFailed === 1,
    coalesceLatest: row.coalesceLatest === 1,
    authorizationSourceEventId: row.authorizationSource?.eventId ?? null,
  };
}

export type ScheduleResult = { ok: true; value: unknown } | { ok: false; error: { code: string; message: string } };

export function scheduleContentVersion(row: ScheduleRow): string {
  return createHash('sha256').update(JSON.stringify([
    row.conversationId, row.agentId, row.displayName, row.cron, row.prompt, row.postMode,
    row.script ?? '', row.scriptRunner, row.scriptCwd ?? '', row.scriptShell,
    row.scriptTimeoutMs, row.skipIfEmpty, row.skipIfFailed, row.coalesceLatest,
  ])).digest('hex');
}

export function scheduleMutationCaller(
  previous: ToolCaller | null, caller: ToolCaller | undefined, patch: Partial<ScheduleUpsertInput>,
): ToolCaller | null {
  const executionKeys = ['conversationId', 'agentId', 'displayName', 'cron', 'prompt', 'postMode', 'script',
    'scriptRunner', 'scriptCwd', 'scriptShell', 'scriptTimeoutMs', 'skipIfEmpty', 'skipIfFailed', 'coalesceLatest'] as const;
  if (!executionKeys.some(key => patch[key] !== undefined)) return previous;
  const identity = (origin: ToolCaller | undefined | null) => {
    const source = toolExecutionSource(origin ?? undefined);
    if (!source || !origin) return undefined;
    const bot = source === 'bot';
    const actor = bot ? origin.actorBotId : origin.actorAadId;
    if (!actor) return undefined;
    return JSON.stringify([
      bot ? 'bot' : ['teams', 'web-ui', 'test-chat'].includes(source) ? 'human' : source,
      actor.toLowerCase(), bot ? undefined : origin.actorBotId?.toLowerCase(),
    ]);
  };
  const known = identity(previous);
  return known && known === identity(caller) ? previous : null;
}

export function createScheduleOperations(deps: BuildScheduleToolsDeps) {
  const log = getLogger('schedule-tools', { conversationId: deps.conversationId });
  const scopeContext = scheduleScopeContext(deps.conversationId, deps.conversationKind, deps.chatParentId);
  return async ({
      action,
      id,
      cron,
      prompt,
      displayName,
      enabled,
      coalesceLatest,
      scope,
      channelPostMode,
      chatPostMode,
      authorizationSourceEventId,
      ...scriptFields
    }: ManageCronScheduleArgs) => {
      if (
        deps.readOnly
        && action !== 'list'
        && action !== 'get'
      ) {
        return errResult(
          'READ_ONLY_TEST_CHAT',
          'Cron schedules are read-only in test chats; use list/get here and make changes from the real conversation.',
        );
      }
      if (scopeContext.isChat && !deps.conversations) {
        return errResult('CHAT_SCOPE_UNAVAILABLE', 'Current Teams chat scope cannot be resolved.');
      }
      const scopeName = scopeContext.isChat ? 'Teams chat' : scopeContext.isChannel ? 'channel/post scope' : 'conversation';
      if (scope === 'all_posts' && action !== 'list') {
        return errResult('INVALID_ARGS', "scope 'all_posts' is only valid for list.");
      }
      const requestedScope = scope === 'all_posts' ? undefined : scope;
      const resolveOwner = ():
        | { conversationId: string; err?: undefined }
        | { conversationId?: undefined; err: ScheduleResult } => {
        const conversationId = scheduleOwnerForScope(scopeContext, requestedScope);
        if (conversationId && chatPostMode !== undefined && chatPostMode !== 'current') {
          return { conversationId: scopeContext.chatParentId ?? conversationId };
        }
        if (conversationId) return { conversationId };
        if (!scopeContext.isChannel) {
          return { err: errResult('INVALID_SCOPE', '`scope` only applies inside a Teams channel') };
        }
        return {
          err: errResult(
            'INVALID_SCOPE',
            requestedScope === 'current_post'
              ? 'There is no current post on the channel root. Use scope `current_channel` or call from a post.'
              : `scope '${String(requestedScope)}' is not available here`,
          ),
        };
      };
      const isInScope = (row: ScheduleRow) =>
        visibleScheduleScope(scopeContext, scheduleFireTarget(row), deps.conversations) !== null;
      // Channel posts are public within the channel, so id-addressed actions reach any
      // schedule in this channel. Listing stays scoped unless scope `all_posts` is set.
      const inCurrentChannel = (row: ScheduleRow) => {
        const channelId = scopeContext.isChannel ? scopeContext.channelId : null;
        if (!channelId) return false;
        const target = scheduleFireTarget(row);
        return target === channelId || channelScopeId(target) === channelId;
      };
      const isVisible = (row: ScheduleRow) => isInScope(row) || inCurrentChannel(row);

      const resolvePostMode = (): { postMode?: SchedulePostMode; err?: ScheduleResult } => {
        if (chatPostMode !== undefined) {
          if (!scopeContext.isChat) {
            return { err: errResult('CHAT_MODE_REQUIRES_CHAT', '`chatPostMode` only applies to personal and group chats.') };
          }
          if (channelPostMode !== undefined) {
            return { err: errResult('INVALID_ARGS', '`chatPostMode` and `channelPostMode` cannot be combined.') };
          }
          if (!['current', 'main', 'new_thread'].includes(chatPostMode)) {
            return { err: errResult('INVALID_ARGS', 'Unknown `chatPostMode`.') };
          }
          return { postMode: chatPostMode === 'new_thread' ? 'new_thread' : 'default' };
        }
        if (channelPostMode === undefined) return {};
        if (channelPostMode === 'new_post') {
          if (!scopeContext.isChannel) {
            return { err: errResult('NEW_POST_REQUIRES_CHANNEL', `'new_post' only applies to channel conversations (this one is '${deps.conversationKind}').`) };
          }
          return { postMode: 'new_post' };
        }
        return { postMode: 'default' };
      };
      try {
        const scriptGate = scheduleScriptGateSchema.safeParse(scriptFields);
        if (!scriptGate.success) {
          return errResult('INVALID_ARGS', scriptGate.error.message);
        }
        switch (action) {
          case 'create': {
            if (!cron || !cron.trim()) return errResult('INVALID_ARGS', 'create requires a non-empty `cron`');
            if (!prompt || !prompt.trim()) return errResult('INVALID_ARGS', 'create requires a non-empty `prompt`');
            const trimmed = cron.trim();
            const { postMode, err } = resolvePostMode();
            if (err) return err;
            const owner = resolveOwner();
            if (owner.err) return owner.err;
            let nextFireAt: number;
            try {
              nextFireAt = nextFire(trimmed, Date.now());
            } catch (err) {
              return errResult('INVALID_CRON', (err as Error).message);
            }
            const input: ScheduleUpsertInput = {
              id: newScheduleId(),
              conversationId: owner.conversationId,
              cron: trimmed,
              prompt,
              displayName,
              postMode: postMode ?? 'default',
              enabled: enabled !== false,
              coalesceLatest: coalesceLatest === true,
              nextFireAt,
              toolCaller: deps.getToolCaller?.() ?? null,
              ...scriptGate.data,
            };
            if (
              input.coalesceLatest
              && !isScheduleConfigCoalesceEligible({
                conversationId: input.conversationId,
                conversationKind: deps.conversations?.get(input.conversationId)?.kind ?? deps.conversationKind,
                postMode: input.postMode,
                script: input.script,
              })
            ) {
              return errResult(
                'COALESCE_UNSUPPORTED',
                '`coalesceLatest` only applies to scriptless schedules bound to an existing conversation (not channel roots, new_post, or new_thread).',
              );
            }
            if (authorizationSourceEventId && !deps.getAuthorizationSource) {
              throw new ScheduleAuthorizationError('An original Owner-message source is required to bind this task.');
            }
            input.authorizationSource = deps.getAuthorizationSource?.(input, authorizationSourceEventId) ?? null;
            const row = deps.schedules.insert(input);
            log.info('created', {
              id: row.id,
              cron: row.cron,
              scope: visibleScheduleScope(scopeContext, scheduleFireTarget(row), deps.conversations),
              postMode: row.postMode,
              nextFireAt: iso(nextFireAt),
            });
            return okText(summarize(row, scopeContext, deps.conversations));
          }

          case 'list': {
            if (scope === 'all_posts') {
              if (!scopeContext.isChannel || !scopeContext.channelId) {
                return errResult('INVALID_ARGS', "scope 'all_posts' is only available in a channel.");
              }
              return okText(deps.schedules.list().filter(inCurrentChannel)
                .map((row) => summarize(row, scopeContext, deps.conversations)));
            }
            let rows = deps.schedules.list().filter(isInScope);
            if (requestedScope !== undefined) {
              const owner = resolveOwner();
              if (owner.err) return owner.err;
              rows = rows.filter((row) => scheduleFireTarget(row) === owner.conversationId);
            }
            return okText(rows.map((row) => summarize(row, scopeContext, deps.conversations)));
          }

          case 'get': {
            if (!id) return errResult('INVALID_ARGS', 'get requires `id`');
            const row = deps.schedules.get(id);
            if (!row) return errResult('NOT_FOUND', `no schedule with id ${id}`);
            if (!isVisible(row)) {
              return errResult('NOT_OWNER', `schedule ${id} is outside the current ${scopeName}`);
            }
            return okText(summarize(row, scopeContext, deps.conversations));
          }

          case 'disable':
          case 'enable': {
            if (!id) return errResult('INVALID_ARGS', `${action} requires \`id\``);
            const existing = deps.schedules.get(id);
            if (!existing) return errResult('NOT_FOUND', `no schedule with id ${id}`);
            if (!isVisible(existing)) {
              return errResult('NOT_OWNER', `schedule ${id} is outside the current ${scopeName}`);
            }
            const row = deps.schedules.update(id, { enabled: action === 'enable' });
            log.info(action === 'enable' ? 'enabled' : 'disabled', { id });
            return okText(summarize(row, scopeContext, deps.conversations));
          }

          case 'update': {
            if (!id) return errResult('INVALID_ARGS', 'update requires `id`');
            const existing = deps.schedules.get(id);
            if (!existing) return errResult('NOT_FOUND', `no schedule with id ${id}`);
            if (!isVisible(existing)) {
              return errResult('NOT_OWNER', `schedule ${id} is outside the current ${scopeName}`);
            }
            const patch: Partial<ScheduleUpsertInput> = { ...scriptGate.data };
            if (cron !== undefined) {
              const trimmed = cron.trim();
              if (!trimmed) return errResult('INVALID_ARGS', '`cron` cannot be empty');
              try {
                patch.nextFireAt = nextFire(trimmed, Date.now());
              } catch (err) {
                return errResult('INVALID_CRON', (err as Error).message);
              }
              patch.cron = trimmed;
            }
            if (prompt !== undefined) patch.prompt = prompt;
            if (displayName !== undefined) patch.displayName = displayName;
            if (enabled !== undefined) patch.enabled = enabled;
            if (coalesceLatest !== undefined) patch.coalesceLatest = coalesceLatest;
            if (requestedScope !== undefined || chatPostMode !== undefined) {
              const owner = resolveOwner();
              if (owner.err) return owner.err;
              patch.conversationId = owner.conversationId;
            }
            if (channelPostMode !== undefined || chatPostMode !== undefined) {
              const { postMode, err } = resolvePostMode();
              if (err) return err;
              patch.postMode = postMode;
            }
            const effectiveCoalesceLatest = patch.coalesceLatest !== undefined
              ? patch.coalesceLatest
              : existing.coalesceLatest === 1;
            const targetConversationId = patch.conversationId ?? existing.conversationId;
            if (
              effectiveCoalesceLatest
              && (patch.coalesceLatest === true
                || patch.script !== undefined
                || patch.postMode !== undefined
                || patch.conversationId !== undefined)
              && !isScheduleConfigCoalesceEligible({
                conversationId: targetConversationId,
                conversationKind: deps.conversations?.get(targetConversationId)?.kind ?? deps.conversationKind,
                postMode: patch.postMode ?? existing.postMode,
                script: patch.script !== undefined ? patch.script : existing.script,
              })
            ) {
              return errResult(
                'COALESCE_UNSUPPORTED',
                '`coalesceLatest` only applies to scriptless schedules bound to an existing conversation (not channel roots, new_post, or new_thread).',
              );
            }
            patch.toolCaller = scheduleMutationCaller(existing.toolCaller, deps.getToolCaller?.(), patch);
            if (authorizationSourceEventId
              || scheduleAuthorizationTaskVersion(existing) !== scheduleAuthorizationTaskVersion({ ...existing, ...patch })) {
              if (authorizationSourceEventId && !deps.getAuthorizationSource) {
                throw new ScheduleAuthorizationError('An original Owner-message source is required to bind this task.');
              }
              patch.authorizationSource = deps.getAuthorizationSource?.({ ...existing, ...patch }, authorizationSourceEventId) ?? null;
              if (existing.authorizationSource && !patch.authorizationSource) {
                throw new ScheduleAuthorizationError('A bound task needs an applicable Owner source for changed content.');
              }
              if (authorizationSourceEventId && patch.authorizationSource) {
                patch.toolCaller = deps.getToolCaller?.() ?? null;
              }
            }
            const row = deps.schedules.update(id, patch);
            log.info('updated', { id, fields: Object.keys(patch) });
            return okText(summarize(row, scopeContext, deps.conversations));
          }

          case 'delete': {
            if (!id) return errResult('INVALID_ARGS', 'delete requires `id`');
            const existing = deps.schedules.get(id);
            if (!existing) return errResult('NOT_FOUND', `no schedule with id ${id}`);
            if (!isVisible(existing)) {
              return errResult('NOT_OWNER', `schedule ${id} is outside the current ${scopeName}`);
            }
            deps.schedules.delete(id);
            log.info('deleted', { id });
            return okText({ ok: true, id });
          }

          default:
            return errResult('INVALID_ARGS', `unknown action ${String(action)}`);
        }
      } catch (err) {
        log.warn('manage_cron_schedule failed', { action, err: (err as Error).stack ?? String(err) });
        if (err instanceof ScheduleAuthorizationError) return errResult(err.code, err.message);
        return errResult('INTERNAL', (err as Error).message);
      }
    };
}

// ---- result helpers --------------------------------------------------------

function okText(payload: unknown): ScheduleResult {
  return { ok: true, value: payload };
}

function errResult(code: string, message: string): ScheduleResult {
  return { ok: false, error: { code, message } };
}
