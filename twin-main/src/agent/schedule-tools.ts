// Copyright (c) Microsoft Corporation.
// Licensed under the MIT License.

import { defineTool, type Tool, type ToolResultObject } from '@microsoft/copilot-sdk';
import { z } from 'zod';
import { scheduleScopeContext } from '../schedule/scope.js';
import { createScheduleOperations, scheduleScriptGateSchema, type BuildScheduleToolsDeps } from '../schedule/operations.js';
export type { BuildScheduleToolsDeps } from '../schedule/operations.js';

function describeCurrentContext(context: ReturnType<typeof scheduleScopeContext>): string {
  if (context.isChat) {
    return `Current context: ${context.chatParentId ? 'message thread in a Teams chat' : 'Teams chat'}.
List and manage all schedules in this Teams chat, including its message threads and retained Twin personal contexts. No other chat is accessible.
Creation or explicit delivery changes use chatPostMode: current (default) binds here; main binds the parent Twin context, or itself at chat level; new_thread creates a fresh message thread per fire. Omit delivery controls when keeping an existing schedule's destination.`;
  }
  if (!context.isChannel) return 'Current context: conversation. Schedules belong to this conversation and fire here.';
  if (!context.postId) return 'Current context: channel. Schedules are shared by this channel; each fire creates a new post.';
  return `Current context: channel post.
Scopes: current_post (default), current_channel, or all_posts (list only; whole channel).
channelPostMode: reply (default) or new_post. A schedule in another post of this channel can be managed by id; create binds here. Other channels are not accessible.`;
}

export function createScheduleHandler(deps: BuildScheduleToolsDeps) {
  const manage = createScheduleOperations(deps);
  return async (args: Parameters<typeof manage>[0]): Promise<ToolResultObject> => {
    const result = await manage(args);
    return result.ok
      ? { resultType: 'success', textResultForLlm: JSON.stringify(result.value, null, 2) }
      : { resultType: 'failure', textResultForLlm: JSON.stringify({ error: result.error }),
        error: `${result.error.code}: ${result.error.message}` };
  };
}

export function buildScheduleTools(deps: BuildScheduleToolsDeps): Tool<any>[] {
  const context = scheduleScopeContext(deps.conversationId, deps.conversationKind, deps.chatParentId);
  const common = z.object({
    action: z.enum(['create', 'list', 'get', 'update', 'disable', 'enable', 'delete']).describe('operation to perform'),
    id: z.string().optional().describe('required for get, update, disable, enable, and delete'),
    cron: z.string().optional().describe('5-field cron expression for create/update, e.g. "0 9 * * 1-5"'),
    prompt: z.string().optional().describe('message delivered when the schedule fires'),
    displayName: z.string().optional().describe('optional label'),
    enabled: z.boolean().optional().describe('active state; create defaults to true'),
    coalesceLatest: z.boolean().optional().describe(
      'optional opt-in (default false): keep at most one queued latest successor while busy; only for scriptless schedules bound to an existing conversation'),
    authorizationSourceEventId: z.string().min(1).optional().describe(
      `Optional create/update binding for ${context.isChat ? 'pure-model chat new-thread' : 'channel new-post'} tasks only. `
      + 'Reply/current-thread tasks do not support or require this binding; omit it without changing their destination. '
      + 'Eligible creates use the current Owner message when omitted; bind legacy tasks explicitly. Quotes or caller identity are not grants.'),
    ...scheduleScriptGateSchema.shape,
  });
  return [defineTool('manage_cron_schedule', {
    description: `Manage persistent 5-field cron schedules and ongoing monitoring. Use manage_schedule for short timers or brief in-session polling.
Actions: create (requires cron + prompt), list, get, update, enable, disable, delete.
Optional local script gate: empty stdout or failure skips the model by default.
${describeCurrentContext(context)}
${deps.readOnly ? 'Read-only test chat: only list and get are available.' : ''}`.trim(),
    parameters: context.postId ? common.extend({
      scope: z.enum(['current_channel', 'current_post', 'all_posts']).optional().describe(
        'create/update owner or list filter: current_post (default) or current_channel; all_posts (list only) lists the channel and every post in it'),
      channelPostMode: z.enum(['reply', 'new_post']).optional().describe('create/update delivery for current_post: reply (default) or new_post'),
    }) : context.isChat ? common.extend({
      chatPostMode: z.enum(['current', 'main', 'new_thread']).optional().describe(
        'create/update delivery: current (default) binds the current main/thread; main binds its exact main; new_thread binds the main and creates a fresh thread per fire'),
    }) : common,
    skipPermission: true, handler: createScheduleHandler(deps),
  })];
}
