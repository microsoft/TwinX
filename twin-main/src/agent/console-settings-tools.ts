// Copyright (c) Microsoft Corporation.
// Licensed under the MIT License.

import { randomUUID } from 'node:crypto';
import type { Tool, ToolInvocation } from '@microsoft/copilot-sdk';
import { z } from 'zod';
import { ConsoleSettingsError, ConsoleSettingSchema, ConsoleQuerySchema, type ConsoleSettings } from '../console-settings.js';
import { getLogger } from '../log.js';
import { ProgressVisibilitySchema } from '../config.js';
import type { ConsoleSettingsCommands } from './console-settings-commands.js';

const log = getLogger('console-settings-tools');
const progressSettings = new Set(['main-agent-tracker', 'copilot-subagent-tracker']);
const argumentsSchema = z.object({
  action: z.enum(['list', 'get', 'propose', 'set']),
  setting: ConsoleSettingSchema.optional(),
  conversationId: z.string().min(1).max(512).optional()
    .describe('For chat/channel-scoped settings (defaults to current chat/channel; threads resolve to shared settings), or optional chat/channel/thread override on main-agent-tracker (omit for bot default).'),
  enabled: z.boolean().nullable().optional().describe('Null resets local-history or main-agent-tracker to its inherited/update-channel default.'),
  mode: z.string().max(64).nullable().optional().describe('See list for the allowed modes of a setting. Null resets agent-mode to the agent default.'),
  visibility: ProgressVisibilitySchema.nullable().optional()
    .describe('Only for Task progress: owner keeps new cards private to the bot owner; public shows progress metadata in the conversation. Null clears a per-conversation main-agent-tracker override. Existing cards and prior private records are not republished.'),
  emoji: z.string().max(64).optional().describe('Only for reaction-ack.'),
  idleDays: z.number().int().optional().describe('Only for inactive-conversations.'),
  servers: z.array(z.string().min(1).max(64)).optional().describe('Only for builtin-mcp: built-in MCP server IDs to enable for this chat/channel.'),
  steeringProfile: z.enum(['open', 'guarded']).optional().describe('Only for conv-message-processing.'),
  timeZone: z.string().min(1).max(128).optional().describe('Only for working-hours: IANA time zone.'),
  days: z.array(z.number().int().min(0).max(6)).min(1).max(7).optional().describe('Only for working-hours: weekday indices 0 (Sun) to 6 (Sat).'),
  start: z.string().regex(/^\d{2}:\d{2}$/).optional().describe('Only for working-hours: window start HH:MM.'),
  end: z.string().regex(/^\d{2}:\d{2}$/).optional().describe('Only for working-hours: window end HH:MM.'),
}).strict();

interface SettingsActor { aadId?: string; source?: string; turnId?: string; botId?: string; mri?: string }

export function buildConsoleSettingsTools(input: {
  conversationId: string;
  configurationConversationId?: string;
  ownerAadId: string;
  readOnly?: boolean;
  personal?: boolean;
  canPropose?: () => boolean;
  canSet?: () => boolean;
  commands?: () => ConsoleSettingsCommands | undefined;
  actor: () => SettingsActor | undefined;
  sessionId: () => string | undefined;
  settings: () => ConsoleSettings | undefined;
}): Tool[] {
  return [{
    name: 'twin_settings', defer: 'auto', skipPermission: true,
    description: 'Inspect supported Console settings for this bot. '
      + 'list returns supported keys, values and activation timing, and get reads configured and stored values. '
      + 'propose stages one change without saving, returning the exact command the owner must submit in Teams. '
      + 'set directly saves only Task progress settings (main-agent-tracker, copilot-subagent-tracker) for the current owner. '
      + 'Chat/channel-scoped settings accept an optional conversationId (defaults to the current chat/channel); main-agent-tracker also accepts an optional chat, channel, or thread conversationId to override the bot default. Test chats are read-only.',
    parameters: z.toJSONSchema(argumentsSchema, { io: 'input' }),
    handler: async (raw: unknown, invocation: ToolInvocation) => {
      const requestId = randomUUID();
      try {
        const actor = input.actor();
        const allowedSources = ['teams', 'web-ui', ...(input.readOnly ? ['test-chat'] : [])];
        const authorize = () => {
          const current = input.actor();
          if (!actor || !current || actor.botId || current.botId || actor.mri?.startsWith('28:')
            || current.mri?.startsWith('28:') || !actor.turnId || current.turnId !== actor.turnId
            || actor.aadId?.toLowerCase() !== input.ownerAadId.toLowerCase()
            || current.aadId?.toLowerCase() !== input.ownerAadId.toLowerCase()
            || !allowedSources.includes(actor.source ?? '') || current.source !== actor.source) {
            throw new ConsoleSettingsError('OWNER_REQUIRED', 'Settings require a current, identified owner request.');
          }
          if (invocation.agentId !== undefined || !invocation.toolCallId || !invocation.sessionId
            || invocation.sessionId !== input.sessionId()) {
            throw new ConsoleSettingsError('STALE_SESSION', 'Use the current main conversation session, not a sub-agent.');
          }
        };
        authorize();
        const { action, ...values } = argumentsSchema.parse(raw);
        if (input.readOnly && (action === 'propose' || action === 'set')) {
          throw new ConsoleSettingsError('READ_ONLY', 'Test chats cannot change real bot settings.');
        }
        const settings = input.settings();
        if (!settings) throw new ConsoleSettingsError('SETTINGS_UNAVAILABLE', 'Console settings are not ready.');
        const origin = { conversationId: input.configurationConversationId ?? input.conversationId,
          allowOtherScopes: input.personal && !input.readOnly, ownerOid: actor!.aadId!, sessionId: input.sessionId };
        let result;
        if (action === 'list') {
          z.object({}).strict().parse(values);
          result = { readOnly: !!input.readOnly, settings: settings.catalog() };
        } else if (action === 'get') {
          result = await settings.read(settings.chatQuery(ConsoleQuerySchema.parse(values), origin));
          authorize();
        } else if (action === 'set') {
          const setting = ConsoleSettingSchema.parse(values.setting);
          if (setting === 'security-mode') {
            throw new ConsoleSettingsError(
              'READ_ONLY',
              'Security Mode is read-only from Teams commands. Change it in Local Console → Settings → Security.',
            );
          }
          if (!progressSettings.has(setting)) {
            throw new ConsoleSettingsError('CONFIRMATION_REQUIRED', 'Only Task progress settings can be saved directly. Use propose for other settings.');
          }
          if (!input.canSet?.()) throw new ConsoleSettingsError('SETTINGS_WRITE_NOT_AVAILABLE', 'This conversation cannot change Task progress settings.');
          const guard = () => {
            authorize();
            if (!input.canSet?.()) throw new ConsoleSettingsError('SETTINGS_WRITE_NOT_AVAILABLE', 'This conversation cannot change Task progress settings.');
          };
          result = await settings.update(settings.chatChange({ ...values, setting }, origin).change, guard);
          authorize();
        } else {
          if (actor?.source !== 'teams' || !input.canPropose?.())
            throw new ConsoleSettingsError('PROPOSAL_NOT_AVAILABLE', 'Use Teams /setting in your 1:1 or enabled channel thread.');
          const commands = input.commands?.();
          if (!commands) throw new ConsoleSettingsError('SETTINGS_UNAVAILABLE', 'Console settings are not ready.');
          result = commands.propose(origin, { ...values, setting: ConsoleSettingSchema.parse(values.setting) });
        }
        log.info('console settings operation completed', {
          requestId, action, setting: values.setting, conversationId: input.conversationId,
          originEventId: actor!.turnId, toolCallId: invocation.toolCallId,
          ...('scope' in result ? { scope: result.scope } : {}),
        });
        return { resultType: 'success', textResultForLlm: JSON.stringify(result) };
      } catch (error) {
        log.warn('console settings operation failed', {
          requestId, conversationId: input.conversationId, toolCallId: invocation.toolCallId,
          reason: error instanceof ConsoleSettingsError ? error.code
            : error instanceof z.ZodError ? 'INVALID_INPUT' : 'SETTINGS_OPERATION_FAILED',
        });
        const known = error instanceof ConsoleSettingsError;
        return { resultType: 'failure', textResultForLlm: JSON.stringify({
          error: known ? error.code : error instanceof z.ZodError ? 'INVALID_INPUT' : 'SETTINGS_OPERATION_FAILED',
          message: known ? error.message : error instanceof z.ZodError
            ? 'Invalid setting, value or scope. Use list for supported settings.'
            : 'Could not verify the settings operation.',
          requestId,
        }) };
      }
    },
  }];
}
