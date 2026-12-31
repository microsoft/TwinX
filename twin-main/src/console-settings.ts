// Copyright (c) Microsoft Corporation.
// Licensed under the MIT License.

import { isDeepStrictEqual } from 'node:util';
import { z } from 'zod';
import {
  inactiveConversationsConfigSchema, patchLocalOverridesInactiveConversations,
  patchLocalOverridesMessageProcessing, patchLocalOverridesMonologueFilter, patchLocalOverridesReactionAck,
  patchLocalOverridesCopilotSubagentTracker, patchLocalOverridesMessageEditing,
  patchLocalOverridesMainAgentTracker, readMainAgentTrackerEnabled, resolveMainAgentTrackerEnabled,
  patchLocalOverridesSuggestedActions, patchLocalOverridesWorkiqDefault,
  patchLocalOverridesTwinPeerV2, patchLocalOverridesTwinPeerNetwork,
  patchLocalOverridesPersonalThreads,
  patchLocalOverridesWorkingHours,
  patchLocalOverridesAutoUpdate, patchLocalOverridesAutoUpdateChannel,
  readAutoUpdate, readAutoUpdateChannel,
  patchLocalOverridesLocalHistory,
  readLocalHistoryEnabled, resolveLocalHistoryEnabled, readLocalOverrides, type ConfigPaths, type CopilotSubagentTrackerMode,
  type GlobalMessageProcessingMode, type MonologueFilterMode, type ReactionAckMode,
  resolveSuggestedActionsMode, type SuggestedActionsMode,
  ProgressVisibilitySchema, type ProgressVisibility, type ProgressTrackerSetting,
  DEFAULT_WORKING_HOURS, validateWorkingHoursConfig, type WorkingHoursConfig, type WorkingHoursOverride, type ResolvedWorkingHoursConfig,
} from './config.js';
import { builtinMcpIds, listBuiltinMcpServers } from './agent/builtin-mcp.js';
import { applyMainOverrides, loadMainAgent } from './agent-files/index.js';
import { isKnownReactionType, RANDOM_EMOJI, REACTION_CATALOG } from './agent/reaction-ack.js';
import type { InactiveConversations } from './inactive-conversations.js';
import { isChannelThread, type ConversationsRepo, type MessageProcessingMode, type SteeringProfile } from './repo/conversations.js';
import type { MainAgentOverridesRepo } from './repo/main-agent-overrides.js';
import type { SecurityModeService } from './security-mode-service.js';

export const ConsoleSettingSchema = z.enum([
  'security-mode', 'workiq-default', 'suggested-actions',
  'message-editing', 'copilot-subagent-tracker', 'main-agent-tracker',
  'message-processing', 'monologue-filter', 'reaction-ack', 'inactive-conversations', 'peer-v2', 'local-history',
  'builtin-mcp', 'conv-message-processing', 'conv-enabled',
  'peer', 'personal-threads', 'working-hours', 'agent-mode', 'auto-update', 'update-channel',
]);
const conversationId = z.string().min(1).max(512);
export const MessageProcessingSettingModes = z.enum(['sequential', 'steering', 'steering-open', 'steering-guarded', 'per-conv']);
export const ConvMessageProcessingSettingModes = z.enum(['sequential', 'steering']);
export const SteeringProfileSettingValues = z.enum(['open', 'guarded']);
export const AgentModeSettingModes = z.enum(['autopilot', 'interactive']);
const AllAgentModes = z.enum(['interactive', 'plan', 'autopilot', 'shell']);
export const UpdateChannelSettingModes = z.enum(['stable', 'preview']);
export const MonologueSettingModes = z.enum(['on', 'off', 'auto-delete']);
export const ReactionAckSettingModes = z.enum(['always', 'off', 'chat', 'channel']);
export const ReactionAckSettingEmoji = z.string().max(64).refine(value =>
  value.toLowerCase() === RANDOM_EMOJI || isKnownReactionType(value), 'Select a supported reaction or random.');
const suggestedActionsModes = z.enum(['off', 'at', 'ai']);
const copilotTrackerModes = z.enum(['on', 'off']);
const idleDays = inactiveConversationsConfigSchema.shape.idleDays;
const workingHoursClock = z.string().regex(/^\d{2}:\d{2}$/);
const workingHoursDays = z.array(z.number().int().min(0).max(6)).min(1).max(7)
  .transform(days => [...new Set(days)].sort((a, b) => a - b));
const CONVERSATION_SCOPED_SETTINGS = new Set<string>([
  'builtin-mcp', 'conv-message-processing', 'conv-enabled',
]);
export const isConversationScopedSetting = (setting: string): boolean => CONVERSATION_SCOPED_SETTINGS.has(setting);

export const ConsoleQuerySchema = z.object({
  setting: ConsoleSettingSchema, conversationId: conversationId.optional(),
}).strict().refine(value => isConversationScopedSetting(value.setting) || value.setting === 'main-agent-tracker' || value.conversationId === undefined,
  'Only chat/channel-scoped settings and main-agent-tracker accept conversationId');
export const ConsoleUpdateSchema = z.discriminatedUnion('setting', [
  z.object({ setting: z.literal('workiq-default'), enabled: z.boolean() }).strict(),
  z.object({ setting: z.literal('suggested-actions'), mode: suggestedActionsModes }).strict(),
  z.object({ setting: z.literal('message-editing'), enabled: z.boolean() }).strict(),
  z.object({ setting: z.literal('copilot-subagent-tracker'), mode: copilotTrackerModes.optional(), visibility: ProgressVisibilitySchema.optional() })
    .strict().refine(value => value.mode !== undefined || value.visibility !== undefined, 'Provide a progress setting.'),
  z.object({ setting: z.literal('main-agent-tracker'), conversationId: conversationId.optional(),
    enabled: z.boolean().nullable().optional(), visibility: ProgressVisibilitySchema.nullable().optional() })
    .strict()
    .refine(value => value.enabled !== undefined || value.visibility !== undefined, 'Provide a progress setting.')
    .refine(value => value.conversationId !== undefined || value.visibility !== null,
      'Null visibility is only valid when resetting a chat, channel, or thread override.'),
  z.object({ setting: z.literal('message-processing'), mode: MessageProcessingSettingModes }).strict(),
  z.object({ setting: z.literal('monologue-filter'), mode: MonologueSettingModes }).strict(),
  z.object({ setting: z.literal('reaction-ack'), mode: ReactionAckSettingModes.optional(),
    emoji: ReactionAckSettingEmoji.optional() }).strict().refine(v => v.mode !== undefined || v.emoji !== undefined, 'Provide mode or emoji.'),
  z.object({ setting: z.literal('inactive-conversations'), enabled: z.boolean().optional(),
    idleDays: idleDays.optional() }).strict().refine(v => v.enabled !== undefined || v.idleDays !== undefined, 'Provide enabled or idleDays.'),
  z.object({ setting: z.literal('peer-v2'), enabled: z.boolean() }).strict(),
  z.object({ setting: z.literal('local-history'), enabled: z.boolean().nullable() }).strict(),
  z.object({
    setting: z.literal('builtin-mcp'), conversationId,
    servers: z.array(z.string().min(1).max(64)).transform(list => [...new Set(list)].sort()),
  }).strict(),
  z.object({
    setting: z.literal('conv-message-processing'), conversationId,
    mode: ConvMessageProcessingSettingModes.optional(),
    steeringProfile: SteeringProfileSettingValues.optional(),
  }).strict().refine(v => v.mode !== undefined || v.steeringProfile !== undefined, 'Provide mode or steeringProfile.'),
  z.object({ setting: z.literal('conv-enabled'), conversationId, enabled: z.boolean() }).strict(),
  z.object({ setting: z.literal('peer'), enabled: z.boolean() }).strict(),
  z.object({ setting: z.literal('personal-threads'), enabled: z.boolean() }).strict(),
  z.object({
    setting: z.literal('working-hours'),
    enabled: z.boolean().optional(),
    timeZone: z.string().min(1).max(128).optional(),
    days: workingHoursDays.optional(),
    start: workingHoursClock.optional(),
    end: workingHoursClock.optional(),
  }).strict().refine(
    v => v.enabled !== undefined || v.timeZone !== undefined || v.days !== undefined || v.start !== undefined || v.end !== undefined,
    'Provide a working-hours setting.'),
  z.object({ setting: z.literal('agent-mode'), mode: AgentModeSettingModes.nullable() }).strict(),
  z.object({ setting: z.literal('auto-update'), enabled: z.boolean() }).strict(),
  z.object({ setting: z.literal('update-channel'), mode: UpdateChannelSettingModes }).strict(),
]);
type Setting = z.infer<typeof ConsoleSettingSchema>;
export type ConsoleUpdate = z.infer<typeof ConsoleUpdateSchema>;
type ConsoleQuery = z.infer<typeof ConsoleQuerySchema>;
export interface SettingsChatOrigin { conversationId: string; allowOtherScopes?: boolean }

interface SettingsRuntime {
  getSuggestedActionsMode(): SuggestedActionsMode;
  setSuggestedActionsMode(mode: SuggestedActionsMode): void;
  getMessageEditingEnabled(): boolean;
  setMessageEditingEnabled(enabled: boolean): void;
  getCopilotSubagentTrackerMode(): CopilotSubagentTrackerMode;
  setCopilotSubagentTrackerMode(mode: CopilotSubagentTrackerMode): void;
  getMainAgentTrackerEnabled(conversationId?: string): boolean;
  setMainAgentTrackerEnabled(enabled: boolean | undefined): void;
  getProgressVisibility(setting: ProgressTrackerSetting, conversationId?: string): ProgressVisibility;
  setProgressVisibility(setting: ProgressTrackerSetting, visibility: ProgressVisibility): void;
  isOwnerPersonalChat?(conversationId: string): boolean;
  getGlobalMessageProcessingMode(): GlobalMessageProcessingMode;
  setGlobalMessageProcessingMode(mode: GlobalMessageProcessingMode): void;
  getMonologueFilterMode(): MonologueFilterMode;
  setMonologueFilterMode(mode: MonologueFilterMode): void;
  getReactionAckConfig(): { mode: ReactionAckMode; emoji: string };
  setReactionAckConfig(patch: { mode?: ReactionAckMode; emoji?: string }): void;
  getTwinPeerV2Enabled(): boolean;
  getTwinPeerNetworkEnabled(): boolean;
  getTwinPeerNetworkEligible?(): boolean;
  setTwinPeerNetworkEnabled?(enabled: boolean): Promise<{ restartedWorkers: number }>;
  getPersonalThreadsEnabled?(): boolean;
  setPersonalThreadsEnabled?(enabled: boolean): void;
  getWorkingHoursConfig?(): ResolvedWorkingHoursConfig;
  setWorkingHoursConfig?(config: WorkingHoursConfig): void;
  getLocalHistoryEnabled(): boolean;
  setLocalHistoryEnabled(enabled: boolean | undefined): void;
}

const activation = {
  'security-mode': { when: 'immediate', restartRequired: false,
    detail: 'Read-only from Teams commands. Shows active Security Mode (sandbox, recommended, all-up, or custom) and OS Sandbox lock state; change Security Mode in Local Console → Settings → Security.' },
  'workiq-default': { when: 'new-conversations', restartRequired: false,
    detail: 'WorkIQ is off by default for new chats and channels unless explicitly enabled.' },
  'suggested-actions': { when: 'next-turn', restartRequired: false,
    detail: 'Reply buttons use the configured mode; agent guidance refreshes at the next turn.' },
  'message-editing': { when: 'worker-recreated', restartRequired: true,
    detail: 'Existing conversation workers keep their editing guidance until recreated. No worker was restarted.' },
  'copilot-subagent-tracker': { when: 'next-card', restartRequired: false,
    detail: 'Applies to subsequent Copilot native sub-agent cards. Existing card visibility and old records are not rewritten.' },
  'main-agent-tracker': { when: 'next-turn', restartRequired: false,
    detail: 'Shows a task card after quiet stretches (35 seconds with tool work, 50 seconds without), collapses it on completion, and removes earlier completed cards when a newer one is posted. Existing turns keep their enabled/visibility choice. Null follows the release channel: Preview on, Stable off.' },
  'message-processing': { when: 'next-input', restartRequired: false,
    detail: 'Applies to subsequent input admission; does not restart workers.' },
  'monologue-filter': { when: 'next-turn', restartRequired: false,
    detail: 'Applies to new turns; the current turn retains its delivery mode.' },
  'reaction-ack': { when: 'next-input', restartRequired: false,
    detail: 'Applies to new inbound Teams messages.' },
  'inactive-conversations': { when: 'next-scan', restartRequired: false,
    detail: 'Applies to subsequent inactivity scans; does not re-enable disabled conversations.' },
  'peer-v2': { when: 'client-restarted', restartRequired: true,
    detail: 'Saved for the next Twin client restart. Requires Twin Peer Network to be enabled. No restart was performed.' },
  'local-history': { when: 'next-turn', restartRequired: false,
    detail: 'History folder metadata and proactive guidance refresh next turn without restarting. Native file permissions and saved transcripts are unchanged. Null follows the update-channel default: on in Preview, off otherwise.' },
  'builtin-mcp': { when: 'worker-recreated', restartRequired: true,
    detail: 'Saved for this chat or channel. Run /restart (or restart affected workers) so running sessions load or unload the selected MCP servers.' },
  'conv-message-processing': { when: 'next-input', restartRequired: false,
    detail: 'Applies to subsequent messages in this chat or channel when bot-wide message-processing is per-conv; does not restart workers.' },
  'conv-enabled': { when: 'next-input', restartRequired: false,
    detail: 'Applies immediately on the next inbound message without restarting workers. Re-enabling starts a fresh inactivity window.' },
  peer: { when: 'immediate', restartRequired: false,
    detail: 'Refreshes affected workers so Peer Network tools and discovery take effect. Relay eligibility remains separate.' },
  'personal-threads': { when: 'next-input', restartRequired: false,
    detail: 'Applies to new top-level owner 1:1 messages; existing sessions and follow-up threads are unchanged.' },
  'working-hours': { when: 'immediate', restartRequired: false,
    detail: 'Applies immediately to inbound and outbound delivery for non-allowlisted senders; existing allowlists are preserved.' },
  'agent-mode': { when: 'worker-recreated', restartRequired: true,
    detail: 'Saved for new main sessions; existing workers retain their loaded mode until reloaded. Null reverts to the agent default.' },
  'auto-update': { when: 'immediate', restartRequired: false,
    detail: 'Updates automatic update checks immediately without restarting.' },
  'update-channel': { when: 'immediate', restartRequired: false,
    detail: 'Updates the release channel and refreshes channel-dependent defaults when unset.' },
} satisfies Record<Setting, { when: string; restartRequired: boolean; detail: string }>;

const modeSchemas: Partial<Record<Setting, z.ZodType>> = {
  'security-mode': z.enum(['sandbox', 'recommended', 'all-up', 'custom']),
  'suggested-actions': suggestedActionsModes,
  'copilot-subagent-tracker': copilotTrackerModes,
  'message-processing': MessageProcessingSettingModes,
  'conv-message-processing': ConvMessageProcessingSettingModes,
  'agent-mode': AllAgentModes,
  'update-channel': UpdateChannelSettingModes,
  'monologue-filter': MonologueSettingModes,
  'reaction-ack': ReactionAckSettingModes,
};
const valueSyntax = {
  'security-mode': 'read-only (sandbox|recommended|all-up|custom — manage in Local Console)',
  'workiq-default': 'true|false',
  'suggested-actions': suggestedActionsModes.options.join('|'),
  'message-editing': 'true|false',
  'copilot-subagent-tracker': `${copilotTrackerModes.options.join('|')} or {"visibility":"owner|public"}`,
  'main-agent-tracker': 'true|false|null or {"visibility":"owner|public"}',
  'message-processing': MessageProcessingSettingModes.options.join('|'),
  'monologue-filter': MonologueSettingModes.options.join('|'),
  'reaction-ack': `${ReactionAckSettingModes.options.join('|')} or {"emoji":"random"}`,
  'inactive-conversations': 'true|false or {"idleDays":30}',
  'peer-v2': 'true|false',
  'local-history': 'true|false|null',
  'builtin-mcp': '["workiq"] or []',
  'conv-message-processing': `${ConvMessageProcessingSettingModes.options.join('|')} or {"mode":"steering","steeringProfile":"open|guarded"}`,
  'conv-enabled': 'true|false',
  peer: 'true|false',
  'personal-threads': 'true|false',
  'working-hours': 'true|false or {"enabled":true,"timeZone":"UTC","days":[1,2,3,4,5],"start":"09:00","end":"18:00"}',
  'agent-mode': `${AgentModeSettingModes.options.join('|')}|null`,
  'auto-update': 'true|false',
  'update-channel': UpdateChannelSettingModes.options.join('|'),
} satisfies Record<Setting, string>;

export class ConsoleSettingsError extends Error {
  constructor(public readonly code: string, message: string) { super(message); }
}

export interface AutoUpdateSettingsHooks {
  isDisabled?: () => boolean;
  disabledReason?: string;
  onEnabledChanged?: (enabled: boolean, channel: 'stable' | 'preview') => Promise<void> | void;
  onChannelChanged?: (channel: 'stable' | 'preview') => Promise<void> | void;
}

export class ConsoleSettings {
  private writes = Promise.resolve();
  constructor(private readonly options: {
    botAppId?: string;
    paths: ConfigPaths;
    conversations: Pick<
      ConversationsRepo,
      'get' | 'getEffective' | 'configScopeId' | 'getAutoEnabledBuiltinMcp' | 'setAutoEnabledBuiltinMcp'
      | 'setEnabledBuiltinMcp' | 'setMessageProcessingMode' | 'setSteeringProfile'
      | 'setEnabled' | 'setMainAgentTracker'
    >;
    runtime: SettingsRuntime;
    inactiveConversations: Pick<InactiveConversations, 'getConfig' | 'setConfig'>;
    mainOverrides?: Pick<MainAgentOverridesRepo, 'getAll' | 'withClientDefaults' | 'replaceAll'>;
    securityModeService?: SecurityModeService;
    onWorkingHoursChanged?: () => void;
    autoUpdate?: AutoUpdateSettingsHooks;
  }) {}

  catalog() {
    return ConsoleSettingSchema.options.map(setting => ({
      setting,
      scope: setting === 'main-agent-tracker' ? 'bot-or-chat-or-channel-or-thread'
        : isConversationScopedSetting(setting) ? 'chat-or-channel' : 'bot',
      activation: activation[setting],
      valueSyntax: valueSyntax[setting],
      ...(['main-agent-tracker', 'copilot-subagent-tracker'].includes(setting)
        ? { visibilityChoices: ProgressVisibilitySchema.options } : {}),
      ...(setting === 'reaction-ack' ? { emojiChoices: [RANDOM_EMOJI, ...REACTION_CATALOG.map(row => row.type)] }
        : setting === 'builtin-mcp' ? { availableServers: listBuiltinMcpServers().map(s => s.id) } : {}),
    }));
  }

  private mainOverrides(): Pick<MainAgentOverridesRepo, 'getAll' | 'withClientDefaults' | 'replaceAll'> {
    if (!this.options.mainOverrides) throw new ConsoleSettingsError('SETTINGS_UNAVAILABLE', 'Main agent overrides are unavailable.');
    return this.options.mainOverrides;
  }

  private mergeWorkingHours(
    base: WorkingHoursOverride | undefined,
    change: Extract<ConsoleUpdate, { setting: 'working-hours' }>,
  ): WorkingHoursConfig {
    const fallback = (this.options.runtime.getWorkingHoursConfig?.() ?? { config: DEFAULT_WORKING_HOURS }).config;
    const merged: WorkingHoursConfig = {
      enabled: base?.enabled ?? fallback.enabled,
      timeZone: base?.timeZone ?? fallback.timeZone,
      days: base?.days ?? fallback.days,
      start: base?.start ?? fallback.start,
      end: base?.end ?? fallback.end,
      allowedPeople: Array.isArray(base?.allowedPeople) ? base.allowedPeople : fallback.allowedPeople,
      allowedBots: Array.isArray(base?.allowedBots) ? base.allowedBots : fallback.allowedBots,
      ...(change.enabled !== undefined ? { enabled: change.enabled } : {}),
      ...(change.timeZone !== undefined ? { timeZone: change.timeZone } : {}),
      ...(change.days !== undefined ? { days: change.days } : {}),
      ...(change.start !== undefined ? { start: change.start } : {}),
      ...(change.end !== undefined ? { end: change.end } : {}),
    };
    try {
      return validateWorkingHoursConfig(merged);
    } catch (error) {
      throw new ConsoleSettingsError('INVALID_WORKING_HOURS', (error as Error).message);
    }
  }

  private validateChange(change: ConsoleUpdate, validateWorkingHoursFromRuntime = false): void {
    if (change.setting === 'builtin-mcp') {
      const known = builtinMcpIds();
      const unknown = change.servers.filter(id => !known.has(id));
      if (unknown.length > 0) {
        throw new ConsoleSettingsError('INVALID_BUILTIN_MCP',
          `Unknown built-in MCP server(s): ${unknown.join(', ')}. Available: ${[...known].join(', ') || '(none)'}.`);
      }
    } else if (change.setting === 'peer') {
      if (!this.options.runtime.getTwinPeerNetworkEligible?.()) {
        throw new ConsoleSettingsError('PEER_NETWORK_NOT_ELIGIBLE', 'Twin Peer Network is not enabled for this account.');
      }
    } else if (change.setting === 'working-hours' && validateWorkingHoursFromRuntime) {
      this.mergeWorkingHours(undefined, change);
    } else if (change.setting === 'agent-mode') {
      this.mainOverrides();
    } else if (change.setting === 'main-agent-tracker' && change.conversationId && change.visibility === 'public') {
      if (this.options.runtime.isOwnerPersonalChat?.(change.conversationId)) {
        throw new ConsoleSettingsError('OWNER_PERSONAL_VISIBILITY_FIXED',
          'Owner 1:1 chats always use owner-only visibility.');
      }
    } else if (change.setting === 'auto-update') {
      if (change.enabled && this.options.autoUpdate?.isDisabled?.()) {
        throw new ConsoleSettingsError('SELF_UPDATE_DISABLED',
          this.options.autoUpdate.disabledReason ?? 'Self-update is disabled in this environment.');
      }
    }
  }

  private scope(query: ConsoleQuery) {
    if (query.setting === 'main-agent-tracker') {
      if (!query.conversationId) return { kind: 'bot' as const, id: this.options.botAppId ?? null };
      const row = this.options.conversations.get(query.conversationId);
      if (!row) throw new ConsoleSettingsError('UNKNOWN_CONVERSATION', 'The selected chat, channel, or thread is unknown.');
      const kind = isChannelThread(row.id, row.kind) || row.chatParentId || row.personalScopeId
        ? 'thread' as const : row.kind === 'channel' ? 'channel' as const : 'chat' as const;
      return { kind, id: row.id };
    }
    if (!isConversationScopedSetting(query.setting)) return { kind: 'bot' as const, id: this.options.botAppId ?? null };
    if (!query.conversationId) throw new ConsoleSettingsError('CONVERSATION_REQUIRED', 'Select a known chat or channel.');
    const id = this.options.conversations.configScopeId(query.conversationId);
    const row = this.options.conversations.get(id);
    if (!row) throw new ConsoleSettingsError('UNKNOWN_CONVERSATION', 'The selected chat or channel is unknown.');
    return { kind: row.kind === 'channel' ? 'channel' as const : 'chat' as const, id };
  }

  chatQuery(input: ConsoleQuery, origin: SettingsChatOrigin): ConsoleQuery {
    const query = ConsoleQuerySchema.parse(input);
    if (query.setting === 'main-agent-tracker') {
      if (!query.conversationId) return { setting: query.setting };
      const target = query.conversationId;
      const { conversations } = this.options;
      if (!origin.allowOtherScopes) {
        const originScope = conversations.configScopeId(origin.conversationId);
        if (target !== origin.conversationId && target !== originScope) {
          throw new ConsoleSettingsError('OTHER_SCOPE_NOT_ALLOWED',
            'Use your 1:1 with this bot to manage another chat, channel, or thread.');
        }
      }
      return { setting: query.setting, conversationId: this.scope({ setting: query.setting, conversationId: target }).id! };
    }
    if (!isConversationScopedSetting(query.setting)) return { setting: query.setting };
    const target = query.conversationId ?? origin.conversationId;
    const { conversations } = this.options;
    if (!origin.allowOtherScopes && conversations.configScopeId(origin.conversationId) !== conversations.configScopeId(target))
      throw new ConsoleSettingsError('OTHER_SCOPE_NOT_ALLOWED', 'Use your 1:1 with this bot to manage another chat or channel.');
    return { setting: query.setting, conversationId: this.scope({ setting: query.setting, conversationId: target }).id! };
  }

  chatChange({ conversationId, ...input }: { setting: Setting; conversationId?: string }, origin: SettingsChatOrigin) {
    if (input.setting === 'security-mode') {
      throw new ConsoleSettingsError(
        'READ_ONLY',
        'Security Mode is read-only from Teams commands. Change it in Local Console → Settings → Security.',
      );
    }
    const query = this.chatQuery({ setting: input.setting, conversationId }, origin);
    const change = ConsoleUpdateSchema.parse({ ...input, ...query });
    this.validateChange(change, true);
    return { change, scope: this.scope(query), activation: activation[change.setting] };
  }

  async read(input: unknown) {
    const query = ConsoleQuerySchema.parse(input);
    const scope = this.scope(query);
    const saved = await readLocalOverrides(this.options.paths, true);
    const runtime = this.options.runtime;
    let configured: Record<string, unknown>;
    let stored: Record<string, unknown> | null;
    let active: Record<string, unknown> | undefined;
    switch (query.setting) {
      case 'security-mode': {
        const svc = this.options.securityModeService;
        if (!svc) throw new ConsoleSettingsError('SETTINGS_UNAVAILABLE', 'Security Mode status is unavailable.');
        const status = svc.getStatus();
        configured = {
          mode: status.currentMode,
          sandboxActive: status.sandboxActive,
          hostReadiness: status.hostReadiness.state,
          externalTools: status.effectiveExternalTools,
          aiReplyCheck: status.effectiveAiReplyCheck,
          sharedWorkiq: status.currentDraft.sharedWorkiq,
        };
        stored = saved?.sandbox !== undefined ? { sandboxEnabled: saved.sandbox?.enabled !== false } : null;
        break;
      }
      case 'workiq-default':
        configured = { enabled: this.options.conversations.getAutoEnabledBuiltinMcp().includes('workiq') };
        stored = saved?.autoEnabledBuiltinMcp ? { enabled: saved.autoEnabledBuiltinMcp.includes('workiq') } : null;
        break;
      case 'suggested-actions':
        configured = { mode: runtime.getSuggestedActionsMode() };
        stored = saved?.mentionCompose ? { mode: resolveSuggestedActionsMode(saved.mentionCompose) } : null;
        break;
      case 'message-editing':
        configured = { enabled: runtime.getMessageEditingEnabled() };
        stored = saved?.messageEditing ? { enabled: saved.messageEditing.enabled } : null;
        break;
      case 'copilot-subagent-tracker':
        configured = { mode: runtime.getCopilotSubagentTrackerMode(), visibility: runtime.getProgressVisibility(query.setting) };
        stored = saved?.copilotSubagentTracker ? { ...saved.copilotSubagentTracker } : null;
        break;
      case 'main-agent-tracker': {
        if (query.conversationId) {
          const own = this.options.conversations.get(scope.id!);
          configured = {
            enabled: runtime.getMainAgentTrackerEnabled(scope.id!),
            visibility: runtime.getProgressVisibility(query.setting, scope.id!),
          };
          const storedPatch: Record<string, unknown> = {};
          if (own?.mainAgentTrackerEnabled !== null && own?.mainAgentTrackerEnabled !== undefined) {
            storedPatch.enabled = own.mainAgentTrackerEnabled;
          }
          if (own?.mainAgentTrackerVisibility !== null && own?.mainAgentTrackerVisibility !== undefined) {
            storedPatch.visibility = own.mainAgentTrackerVisibility;
          }
          stored = Object.keys(storedPatch).length ? storedPatch : null;
          break;
        }
        const enabled = resolveMainAgentTrackerEnabled(saved?.mainAgentTracker, false);
        configured = { enabled: runtime.getMainAgentTrackerEnabled(), visibility: runtime.getProgressVisibility(query.setting) };
        stored = typeof saved?.mainAgentTracker?.enabled === 'boolean' || saved?.mainAgentTracker?.visibility !== undefined
          ? { ...saved.mainAgentTracker, ...(typeof saved.mainAgentTracker.enabled === 'boolean' ? { enabled } : {}) } : null;
        break;
      }
      case 'message-processing':
        configured = { mode: runtime.getGlobalMessageProcessingMode() };
        stored = saved?.messageProcessing ? { mode: saved.messageProcessing.mode } : null;
        break;
      case 'monologue-filter':
        configured = { mode: runtime.getMonologueFilterMode() };
        stored = saved?.monologueFilter
          ? { mode: saved.monologueFilter.mode ?? (saved.monologueFilter.enabled === false ? 'off' : 'on') } : null;
        break;
      case 'reaction-ack':
        configured = runtime.getReactionAckConfig();
        stored = saved?.reactionAck ? { mode: saved.reactionAck.mode, emoji: saved.reactionAck.emoji } : null;
        break;
      case 'inactive-conversations':
        configured = this.options.inactiveConversations.getConfig();
        stored = saved?.inactiveConversations
          ? { enabled: saved.inactiveConversations.enabled, idleDays: saved.inactiveConversations.idleDays } : null;
        break;
      case 'peer-v2':
        stored = saved?.twinPeerV2 ? { enabled: saved.twinPeerV2.enabled } : null;
        configured = { enabled: stored?.enabled ?? false };
        active = { enabled: runtime.getTwinPeerV2Enabled() && runtime.getTwinPeerNetworkEnabled() };
        break;
      case 'local-history': {
        const enabled = resolveLocalHistoryEnabled(saved?.localHistory, false);
        configured = { enabled: runtime.getLocalHistoryEnabled() };
        stored = typeof saved?.localHistory?.enabled === 'boolean' ? { enabled } : null;
        break;
      }
      case 'builtin-mcp': {
        const row = this.options.conversations.get(scope.id!)!;
        const servers = [...(row.enabledBuiltinMcp ?? [])].sort();
        configured = { servers };
        stored = row.enabledBuiltinMcp !== null ? { servers } : null;
        break;
      }
      case 'conv-message-processing': {
        const row = this.options.conversations.get(scope.id!)!;
        configured = { mode: row.messageProcessingMode, steeringProfile: row.steeringProfile };
        stored = { mode: row.messageProcessingMode, steeringProfile: row.steeringProfile };
        break;
      }
      case 'conv-enabled': {
        const row = this.options.conversations.get(scope.id!)!;
        const enabled = Number(row.enabled) === 1;
        configured = { enabled };
        stored = { enabled };
        break;
      }
      case 'peer': {
        const eligible = runtime.getTwinPeerNetworkEligible?.() ?? false;
        configured = { enabled: runtime.getTwinPeerNetworkEnabled(), eligible };
        stored = typeof saved?.twinPeerNetwork?.enabled === 'boolean' ? { enabled: saved.twinPeerNetwork.enabled } : null;
        break;
      }
      case 'personal-threads': {
        configured = { enabled: runtime.getPersonalThreadsEnabled?.() ?? false };
        stored = typeof saved?.personalThreads?.enabled === 'boolean' ? { enabled: saved.personalThreads.enabled } : null;
        break;
      }
      case 'working-hours': {
        const current = (runtime.getWorkingHoursConfig?.() ?? { config: DEFAULT_WORKING_HOURS }).config;
        configured = {
          enabled: current.enabled, timeZone: current.timeZone, days: [...current.days], start: current.start, end: current.end,
        };
        const raw = saved?.workingHours;
        stored = raw ? {
          ...(typeof raw.enabled === 'boolean' ? { enabled: raw.enabled } : {}),
          ...(typeof raw.timeZone === 'string' ? { timeZone: raw.timeZone } : {}),
          ...(Array.isArray(raw.days) ? { days: [...raw.days] } : {}),
          ...(typeof raw.start === 'string' ? { start: raw.start } : {}),
          ...(typeof raw.end === 'string' ? { end: raw.end } : {}),
        } : null;
        break;
      }
      case 'agent-mode': {
        const overridesRepo = this.mainOverrides();
        const def = loadMainAgent('default');
        const raw = overridesRepo.getAll('default');
        const effective = applyMainOverrides(def, overridesRepo.withClientDefaults('default', raw)).frontmatter;
        configured = { mode: effective.agentMode };
        stored = typeof raw.agentMode === 'string' ? { mode: raw.agentMode } : null;
        break;
      }
      case 'auto-update': {
        configured = { enabled: await readAutoUpdate(this.options.paths) };
        stored = typeof saved?.autoUpdate === 'boolean' ? { enabled: saved.autoUpdate } : null;
        break;
      }
      case 'update-channel': {
        configured = { mode: await readAutoUpdateChannel(this.options.paths) };
        stored = saved?.autoUpdateChannel === 'stable' || saved?.autoUpdateChannel === 'preview'
          ? { mode: saved.autoUpdateChannel } : null;
        break;
      }
    }
    // Untrusted saved JSON never expands the supported or shareable value set.
    const project = (value: Record<string, unknown> | null) => value && Object.fromEntries(
      Object.entries(value).filter(([key, entry]) => {
        switch (key) {
          case 'enabled': case 'eligible':
          case 'sandboxActive': case 'sandboxEnabled': case 'sharedWorkiq': return typeof entry === 'boolean';
          case 'hostReadiness': case 'externalTools': case 'aiReplyCheck':
            return typeof entry === 'string' && entry.length > 0 && entry.length <= 32;
          case 'mode': return modeSchemas[query.setting]?.safeParse(entry).success === true;
          case 'steeringProfile': return SteeringProfileSettingValues.safeParse(entry).success;
          case 'servers': return z.array(z.string().min(1).max(64)).safeParse(entry).success;
          case 'timeZone': return typeof entry === 'string' && entry.length > 0 && entry.length <= 128;
          case 'days': return z.array(z.number().int().min(0).max(6)).safeParse(entry).success;
          case 'start': case 'end': return workingHoursClock.safeParse(entry).success;
          case 'emoji': return ReactionAckSettingEmoji.safeParse(entry).success;
          case 'idleDays': return idleDays.safeParse(entry).success;
          case 'visibility': return ProgressVisibilitySchema.safeParse(entry).success;
          default: return false;
        }
      }),
    );
    return { setting: query.setting, scope, configured: project(configured)!, stored: project(stored),
      ...(active ? { active } : {}), activation: activation[query.setting] };
  }

  update(input: unknown, authorize?: () => void) {
    const change = ConsoleUpdateSchema.parse(input);
    this.validateChange(change);
    const query = { setting: change.setting,
      ...('conversationId' in change ? { conversationId: change.conversationId } : {}) };
    const write = this.writes.then(async () => {
      authorize?.();
      const before = await this.read(query);
      const beforeWrite = () => {
        authorize?.();
        if (!isDeepStrictEqual(this.scope(query), before.scope))
          throw new ConsoleSettingsError('SCOPE_CHANGED', 'The settings scope changed; check the target and try again.');
      };
      const { paths, runtime } = this.options;
      switch (change.setting) {
        case 'workiq-default': {
          this.options.securityModeService?.assertBotCapabilityAllowed('workiq', change.enabled);
          const ids = await patchLocalOverridesWorkiqDefault(paths, change.enabled, beforeWrite);
          this.options.conversations.setAutoEnabledBuiltinMcp(ids);
          break;
        }
        case 'suggested-actions':
          await patchLocalOverridesSuggestedActions(paths, change.mode, beforeWrite);
          runtime.setSuggestedActionsMode(change.mode);
          break;
        case 'message-editing':
          await patchLocalOverridesMessageEditing(paths, { enabled: change.enabled }, beforeWrite);
          runtime.setMessageEditingEnabled(change.enabled);
          break;
        case 'copilot-subagent-tracker': {
          const { setting, ...patch } = change;
          await patchLocalOverridesCopilotSubagentTracker(paths, patch, beforeWrite);
          if (change.mode !== undefined) runtime.setCopilotSubagentTrackerMode(change.mode);
          if (change.visibility !== undefined) runtime.setProgressVisibility(setting, change.visibility);
          break;
        }
        case 'main-agent-tracker': {
          if (change.conversationId) {
            beforeWrite();
            this.options.conversations.setMainAgentTracker(change.conversationId, {
              enabled: change.enabled,
              visibility: change.visibility,
            });
            break;
          }
          const { setting, conversationId: _cid, ...patch } = change;
          await patchLocalOverridesMainAgentTracker(paths, {
            ...(patch.enabled !== undefined ? { enabled: patch.enabled } : {}),
            ...(patch.visibility !== undefined && patch.visibility !== null ? { visibility: patch.visibility } : {}),
          }, beforeWrite);
          if (change.enabled !== undefined) runtime.setMainAgentTrackerEnabled(change.enabled ?? undefined);
          if (change.visibility !== undefined && change.visibility !== null) runtime.setProgressVisibility(setting, change.visibility);
          break;
        }
        case 'message-processing':
          await patchLocalOverridesMessageProcessing(paths, { mode: change.mode }, beforeWrite);
          runtime.setGlobalMessageProcessingMode(change.mode);
          break;
        case 'monologue-filter':
          await patchLocalOverridesMonologueFilter(paths, { mode: change.mode, enabled: undefined }, beforeWrite);
          runtime.setMonologueFilterMode(change.mode);
          break;
        case 'reaction-ack': {
          const { mode, emoji } = change;
          const patch = { ...(mode !== undefined ? { mode } : {}), ...(emoji !== undefined ? { emoji } : {}) };
          await patchLocalOverridesReactionAck(paths, patch, beforeWrite);
          runtime.setReactionAckConfig(patch);
          break;
        }
        case 'inactive-conversations': {
          const current = this.options.inactiveConversations.getConfig();
          const config = await patchLocalOverridesInactiveConversations(paths,
            { enabled: change.enabled ?? current.enabled, idleDays: change.idleDays ?? current.idleDays }, beforeWrite);
          this.options.inactiveConversations.setConfig(config);
          break;
        }
        case 'peer-v2':
          await patchLocalOverridesTwinPeerV2(paths, change.enabled, beforeWrite);
          break;
        case 'local-history':
          await patchLocalOverridesLocalHistory(paths, change.enabled, beforeWrite);
          runtime.setLocalHistoryEnabled(change.enabled ?? undefined);
          break;
        case 'builtin-mcp':
          if (change.servers.includes('workiq')) {
            this.options.securityModeService?.assertSpaceCapabilityAllowed(before.scope.id!, 'workiq', true);
          }
          beforeWrite();
          this.options.conversations.setEnabledBuiltinMcp(before.scope.id!, change.servers);
          break;
        case 'conv-message-processing':
          beforeWrite();
          if (change.mode !== undefined) {
            this.options.conversations.setMessageProcessingMode(before.scope.id!, change.mode as MessageProcessingMode);
          }
          if (change.steeringProfile !== undefined) {
            this.options.conversations.setSteeringProfile(before.scope.id!, change.steeringProfile as SteeringProfile);
          }
          break;
        case 'conv-enabled':
          beforeWrite();
          this.options.conversations.setEnabled(before.scope.id!, change.enabled);
          break;
        case 'peer':
          await patchLocalOverridesTwinPeerNetwork(paths, change.enabled, beforeWrite);
          await runtime.setTwinPeerNetworkEnabled?.(change.enabled);
          break;
        case 'personal-threads':
          await patchLocalOverridesPersonalThreads(paths, { enabled: change.enabled }, beforeWrite);
          runtime.setPersonalThreadsEnabled?.(change.enabled);
          break;
        case 'working-hours': {
          const savedWh = await patchLocalOverridesWorkingHours(
            paths,
            existing => this.mergeWorkingHours(existing, change),
            beforeWrite,
          );
          runtime.setWorkingHoursConfig?.(savedWh);
          this.options.onWorkingHoursChanged?.();
          break;
        }
        case 'agent-mode': {
          const overridesRepo = this.mainOverrides();
          beforeWrite();
          const next = { ...overridesRepo.getAll('default') };
          if (change.mode === null) delete next.agentMode;
          else next.agentMode = change.mode;
          overridesRepo.replaceAll('default', next);
          break;
        }
        case 'auto-update': {
          await patchLocalOverridesAutoUpdate(paths, change.enabled, undefined, beforeWrite);
          await this.options.autoUpdate?.onEnabledChanged?.(change.enabled, await readAutoUpdateChannel(paths));
          break;
        }
        case 'update-channel': {
          await patchLocalOverridesAutoUpdateChannel(paths, change.mode, beforeWrite);
          await this.options.autoUpdate?.onChannelChanged?.(change.mode);
          break;
        }
      }
      const after = await this.read(query);
      let verified: boolean;
      if (change.setting === 'main-agent-tracker' && change.conversationId) {
        verified = (change.enabled === undefined
            || (change.enabled === null
              ? after.stored?.enabled === undefined
              : after.configured.enabled === change.enabled && after.stored?.enabled === change.enabled))
          && (change.visibility === undefined
            || (change.visibility === null
              ? after.stored?.visibility === undefined
              : after.configured.visibility === change.visibility && after.stored?.visibility === change.visibility));
      } else if ((change.setting === 'local-history' || change.setting === 'main-agent-tracker') && change.enabled === null) {
        verified = (change.setting === 'main-agent-tracker' ? after.stored?.enabled === undefined : after.stored === null)
          && after.configured.enabled === await (change.setting === 'local-history'
            ? readLocalHistoryEnabled(paths) : readMainAgentTrackerEnabled(paths));
        if ('visibility' in change && change.visibility !== undefined)
          verified &&= after.configured.visibility === change.visibility && after.stored?.visibility === change.visibility;
      } else if (change.setting === 'agent-mode' && change.mode === null) {
        verified = after.stored === null && AllAgentModes.safeParse(after.configured.mode).success;
      } else {
        const { setting: _, ...expected } = change;
        const expectedFields = Object.entries(expected).filter(([key]) => key !== 'conversationId');
        verified = expectedFields.every(([key, value]) =>
          value === undefined || (isDeepStrictEqual(after.configured[key], value) && isDeepStrictEqual(after.stored?.[key], value)));
      }
      if (!verified) throw new ConsoleSettingsError('SETTINGS_READBACK_FAILED',
        'The write completed but readback did not match. Settings may have changed; read them before retrying.');
      return { ...after, persisted: true, changed: !isDeepStrictEqual(before.configured, after.configured) };
    });
    this.writes = write.then(() => {}, () => {});
    return write;
  }
}
