// Copyright (c) Microsoft Corporation.
// Licensed under the MIT License.

import { createHash } from 'node:crypto';
import { z } from 'zod';
import {
  EXTERNAL_TOOL_LIMITED_PRESET,
  EXTERNAL_TOOL_QUERY_PRESET,
} from './agent/guardrail-setup-card.js';
import type { ExternalToolMode } from './agent/external-tool-gate.js';
import type { MessageCheckConfig, StoredMessageCheckConfig } from './agent/message-checks.js';
import type { GlobalMessageProcessingMode, SuggestedActionsMode } from './config.js';
import type { ConversationAgentMode } from './repo/conversations.js';
import type { UserAccessMode } from './repo/global-users.js';

export type BuiltinPluginDefaultScope = 'off' | 'personal' | 'all';

export const SettingsPresetIdSchema = z.enum(['strict', 'standard', 'aggressive']);
export type SettingsPresetId = z.infer<typeof SettingsPresetIdSchema>;

export const SettingsPresetApplySchema = z.object({
  presetId: SettingsPresetIdSchema,
  expectedSnapshotDigest: z.string().min(16).max(128),
  acknowledgeMessageChecksCost: z.boolean().optional(),
  acknowledgeAggressiveRisk: z.boolean().optional(),
}).strict();
export type SettingsPresetApplyRequest = z.infer<typeof SettingsPresetApplySchema>;

export type PresetMessageChecksMode = 'on-retry' | 'on' | 'per-conv' | 'off';
export type PresetExternalToolLevel = 'off' | 'none' | 'query' | 'limited' | 'all' | 'custom';

export interface SettingsPresetDiffItem {
  key: string;
  label: string;
  scope: 'Bot' | 'Bot & Chats' | 'Owner 1:1';
  currentValue: string;
  targetValue: string;
  currentLabel: string;
  targetLabel: string;
  changed: boolean;
  activation: string;
  requiresWorkerReload: boolean;
  restartsActiveWorkers?: boolean;
  riskNote?: string;
  settingHash: string;
}

export interface SettingsPresetSummary {
  id: SettingsPresetId;
  name: string;
  shortName: string;
  subtitle: string;
  badge?: string;
  highlights: string[];
  highRisk: boolean;
  diffCount: number;
  changes: SettingsPresetDiffItem[];
  unchanged: SettingsPresetDiffItem[];
  requiresMessageChecksConsent: boolean;
  requiresAggressiveRiskConsent: boolean;
  requiresConfigDiscoveryNotice: boolean;
  restartsActiveWorkersOnToolGateFlip: boolean;
  unsupportedReviewerModel: string | null;
  workerReloadNeeded: boolean;
}

export interface SettingsPresetsStatus {
  snapshotDigest: string;
  alignment: {
    status: 'matched' | 'custom';
    matchedPresetId: SettingsPresetId | null;
    closestPresetId: SettingsPresetId;
    overrideCount: number;
    overrides: SettingsPresetDiffItem[];
  };
  ownerPersonalObserved: boolean;
  ownerPersonalScopeId: string | null;
  sharedWorkiqExplicitCount: number;
  unavailableFields: string[];
  activeWorkersCount: number;
  hasBusyOrQueuedWorkers: boolean;
  unchangedGuardrails: string[];
  presets: SettingsPresetSummary[];
}

export interface SettingsPresetApplyResult {
  ok: true;
  presetId: SettingsPresetId;
  appliedCount: number;
  appliedFields: string[];
  reloadedIdleWorkers: number;
  deferredBusyWorkers: number;
  restartedForToolGate: number;
  status: SettingsPresetsStatus;
}

export class SettingsPresetConsentError extends Error {
  readonly code: 'MESSAGE_CHECKS_CONSENT_REQUIRED' | 'AGGRESSIVE_RISK_CONSENT_REQUIRED';
  constructor(
    code: 'MESSAGE_CHECKS_CONSENT_REQUIRED' | 'AGGRESSIVE_RISK_CONSENT_REQUIRED',
    message: string,
  ) {
    super(message);
    this.name = 'SettingsPresetConsentError';
    this.code = code;
  }
}

export class SettingsPresetConflictError extends Error {
  readonly code: 'STALE_PREVIEW' | 'ACTIVE_TURNS_IN_PROGRESS' | 'UNSUPPORTED_REVIEWER_MODEL';
  readonly status?: SettingsPresetsStatus;
  constructor(
    code: 'STALE_PREVIEW' | 'ACTIVE_TURNS_IN_PROGRESS' | 'UNSUPPORTED_REVIEWER_MODEL',
    message: string,
    status?: SettingsPresetsStatus,
  ) {
    super(message);
    this.name = 'SettingsPresetConflictError';
    this.code = code;
    this.status = status;
  }
}

export interface PresetWorkiqSnapshot {
  /** Bot-wide default for newly created shared chats/channels (`local-overrides.json`). */
  defaultEnabled: boolean;
  /** Number of existing shared chats/channels with explicit per-conversation WorkIQ choices (always preserved). */
  sharedExplicitCount: number;
}

export interface PresetOwnerPersonalSnapshot {
  scopeId: string;
  workiqEnabled: boolean;
  connectorsEnabled: boolean;
  agentModeOverride: ConversationAgentMode | null;
}

export interface PresetMessageChecksSnapshot extends StoredMessageCheckConfig {
  defaultedFromDogfood?: boolean;
  reviewerModelUnsupported?: boolean;
}

export interface SettingsPresetsHost {
  getDefaultAgentMode(): string;
  setDefaultAgentMode(mode: 'interactive' | 'autopilot'): Promise<void>;
  getConfigDiscoveryEnabled(): boolean;
  setConfigDiscoveryEnabled(enabled: boolean): Promise<void>;
  getWorkiqState(): PresetWorkiqSnapshot;
  /** Updates bot-wide WorkIQ default for NEW shared chats/channels only; never rewrites existing shared chats. */
  setWorkiqDefaultForNewShared(enabled: boolean): Promise<void>;
  getOwnerPersonalState(): PresetOwnerPersonalSnapshot | null;
  setOwnerPersonalWorkiq(scopeId: string, enabled: boolean): Promise<void>;
  setOwnerPersonalConnectors(scopeId: string, enabled: boolean): Promise<void>;
  clearOwnerPersonalAgentModeOverride(scopeId: string): Promise<void>;
  getBrowserUsePluginDefault?: () => BuiltinPluginDefaultScope;
  setBrowserUsePluginDefault?: (scope: BuiltinPluginDefaultScope) => Promise<void>;
  getMessageChecksStatus(): PresetMessageChecksSnapshot;
  setMessageChecks(config: MessageCheckConfig, acknowledgeCost: boolean): Promise<void>;
  getMessageProcessingMode(): GlobalMessageProcessingMode;
  setMessageProcessingMode(mode: GlobalMessageProcessingMode): Promise<void>;
  getUserAccessMode(): UserAccessMode;
  setUserAccessMode(mode: UserAccessMode): Promise<void>;
  getExternalToolConfig(): { enabled: boolean; mode: ExternalToolMode; tools?: string[] };
  setExternalToolConfig(
    mode: ExternalToolMode,
    tools: string[] | undefined,
    enabled: boolean,
    opts?: { underRuntimeLock?: boolean },
  ): Promise<{ restartedWorkers: number }>;
  getSuggestedActionsMode(): SuggestedActionsMode;
  setSuggestedActionsMode(mode: SuggestedActionsMode): Promise<void>;
  getMessageEditingEnabled(): boolean;
  setMessageEditingEnabled(enabled: boolean): Promise<void>;
  getMainAgentTrackerEnabled(): boolean;
  setMainAgentTrackerEnabled(enabled: boolean): Promise<void>;
  // Capability-gated optional features.
  getAutoMemoryEnabled?: () => boolean;
  setAutoMemoryEnabled?: (enabled: boolean) => Promise<void>;
  getWorkspaceEnabled?: () => boolean;
  setWorkspaceEnabled?: (enabled: boolean) => Promise<void>;
  getLocalHistoryEnabled?: () => boolean;
  setLocalHistoryEnabled?: (enabled: boolean) => Promise<void>;
  getPersonalForkEnabled?: () => boolean;
  setPersonalForkEnabled?: (enabled: boolean) => Promise<void>;
  getActiveWorkersCount(): number;
  hasBusyOrQueuedWorkers(): boolean;
  /** Optional atomic idle-lock wrapper used when flipping externalToolPolicy off -> on. */
  runWhileIdleForToolGate?: <T>(action: () => Promise<T>, onBusy: () => Error) => Promise<T>;
  reloadIdleWorkers(opts?: { preserveMode?: boolean }): Promise<{ reloaded: number; deferredBusy: number }>;
}

export const UNCHANGED_GUARDRAILS: readonly string[] = Object.freeze([
  'OS command & MCP sandbox policy',
  'Non-owner risk detection & automatic blocking',
  'Managed-settings human approvals & sandbox-bypass approvals',
  'Owner identity verification, cross-conversation isolation, and shared-chat OAuth isolation',
  'Existing per-chat / per-channel overrides (including explicit shared-chat WorkIQ, access, external tools, working hours, and credit caps)',
]);

interface PresetMeta {
  id: SettingsPresetId;
  name: string;
  shortName: string;
  subtitle: string;
  badge?: string;
  highRisk: boolean;
  highlights: string[];
}

const PRESET_META: readonly PresetMeta[] = [
  {
    id: 'strict',
    name: 'Strict',
    shortName: 'Strict',
    subtitle: 'Conservative compliance baseline. Maximum safety, highest friction.',
    badge: 'Conservative',
    highRisk: false,
    highlights: [
      'Interactive mode · AI reply review On + retry',
      'WorkIQ, Connectors & Config discovery Off',
      'Allow list access · External callers Chat only · Sequential queue',
    ],
  },
  {
    id: 'standard',
    name: 'Standard / Balanced',
    shortName: 'Standard',
    subtitle: 'Recommended everyday setup. Smooth 1:1 & team collaboration with safe boundaries.',
    badge: 'Recommended',
    highRisk: false,
    highlights: [
      'Autopilot mode · AI reply review On + retry',
      'WorkIQ & Connectors in Owner 1:1 · Config discovery On',
      'Block list access · Limited external tools (no shell) · Guarded steering',
    ],
  },
  {
    id: 'aggressive',
    name: 'Aggressive / Max Efficiency',
    shortName: 'Aggressive',
    subtitle: 'Maximum autonomy and throughput for power users. Requires explicit risk confirmation.',
    badge: 'High autonomy',
    highRisk: true,
    highlights: [
      'Autopilot mode · AI reply review Off (no review delay or credits)',
      'WorkIQ default On for new shared chats & Owner 1:1 · Config discovery On',
      'Block list access · External callers All tools (incl. shell) · Open steering',
    ],
  },
];

function setsEqual(a: readonly string[], b: readonly string[]): boolean {
  if (a.length !== b.length) return false;
  const set = new Set(a);
  return b.every((item) => set.has(item));
}

export function classifyExternalToolLevel(cfg: {
  enabled: boolean;
  mode: ExternalToolMode;
  tools?: readonly string[];
}): { value: PresetExternalToolLevel; label: string } {
  if (!cfg.enabled) return { value: 'off', label: 'Off (unrestricted)' };
  if (cfg.mode === 'none') return { value: 'none', label: 'Chat only (no tools)' };
  if (cfg.mode === 'all') return { value: 'all', label: 'All tools (incl. shell)' };
  const tools = cfg.tools ?? [];
  if (setsEqual(tools, EXTERNAL_TOOL_LIMITED_PRESET)) {
    return { value: 'limited', label: 'Limited (read & edit files, no shell)' };
  }
  if (setsEqual(tools, EXTERNAL_TOOL_QUERY_PRESET)) {
    return { value: 'query', label: 'Query (read-only)' };
  }
  return { value: 'custom', label: `Custom (${tools.length} tools)` };
}

export function classifyMessageChecksState(status: PresetMessageChecksSnapshot): {
  value: PresetMessageChecksMode;
  label: string;
} {
  if (status.mode === 'on' && status.retryRejectedOutput === true) {
    return { value: 'on-retry', label: 'On + auto-retry' };
  }
  if (status.mode === 'on') {
    return { value: 'on', label: 'On (no retry)' };
  }
  if (status.mode === 'per-conv') {
    return { value: 'per-conv', label: 'Per conversation' };
  }
  return { value: 'off', label: 'Off' };
}

function hasValidOnRetryConsent(status: PresetMessageChecksSnapshot): boolean {
  return (
    status.mode === 'on'
    && status.retryRejectedOutput === true
    && !status.defaultedFromDogfood
    && (status.costConsent === 'fork-authorization-retry-v1'
      || status.costConsent === 'selected-reviewer-model-v1')
  );
}

interface FieldEvaluation {
  item: SettingsPresetDiffItem;
  apply: (ctx: {
    acknowledgeMessageChecksCost: boolean;
    underRuntimeLock: boolean;
  }) => Promise<{ restartedForToolGate?: number } | void>;
}

function buildFieldEvaluations(host: SettingsPresetsHost, presetId: SettingsPresetId): {
  fields: FieldEvaluation[];
  ownerPersonal: PresetOwnerPersonalSnapshot | null;
  requiresMessageChecksConsent: boolean;
  requiresConfigDiscoveryNotice: boolean;
  restartsActiveWorkersOnToolGateFlip: boolean;
  unsupportedReviewerModel: string | null;
} {
  const fields: FieldEvaluation[] = [];
  const ownerPersonal = host.getOwnerPersonalState();

  // 1. Agent mode (bot default + align Owner 1:1 override if conflicting)
  const targetAgentMode: 'interactive' | 'autopilot' = presetId === 'strict' ? 'interactive' : 'autopilot';
  const currentBotAgentMode = host.getDefaultAgentMode();
  const ownerOverrideConflicts = !!ownerPersonal?.agentModeOverride
    && ownerPersonal.agentModeOverride !== targetAgentMode;
  const agentModeChanged = currentBotAgentMode !== targetAgentMode || ownerOverrideConflicts;
  const agentModeLabel = (m: string) => (m === 'autopilot' ? 'Autopilot' : m === 'interactive' ? 'Interactive' : m);
  fields.push({
    item: {
      key: 'agentMode',
      label: 'Agent mode',
      scope: ownerOverrideConflicts ? 'Bot & Chats' : 'Bot',
      currentValue: ownerOverrideConflicts
        ? `${currentBotAgentMode} (1:1: ${ownerPersonal!.agentModeOverride})`
        : currentBotAgentMode,
      targetValue: targetAgentMode,
      currentLabel: ownerOverrideConflicts
        ? `${agentModeLabel(currentBotAgentMode)} (1:1 override: ${agentModeLabel(ownerPersonal!.agentModeOverride!)})`
        : agentModeLabel(currentBotAgentMode),
      targetLabel: agentModeLabel(targetAgentMode),
      changed: agentModeChanged,
      activation: 'Idle workers reload automatically; busy turns finish first',
      requiresWorkerReload: true,
      settingHash: '#/settings?setting=agent-mode',
    },
    apply: async () => {
      if (currentBotAgentMode !== targetAgentMode) {
        await host.setDefaultAgentMode(targetAgentMode);
      }
      if (ownerOverrideConflicts && ownerPersonal) {
        await host.clearOwnerPersonalAgentModeOverride(ownerPersonal.scopeId);
      }
    },
  });

  // 2. Local Config Discovery (bot-wide)
  const currentConfigDiscovery = host.getConfigDiscoveryEnabled();
  const targetConfigDiscovery = presetId !== 'strict';
  const configDiscoveryTurningOn = !currentConfigDiscovery && targetConfigDiscovery;
  fields.push({
    item: {
      key: 'enableConfigDiscovery',
      label: 'Local Config Discovery',
      scope: 'Bot',
      currentValue: String(currentConfigDiscovery),
      targetValue: String(targetConfigDiscovery),
      currentLabel: currentConfigDiscovery ? 'On' : 'Off',
      targetLabel: targetConfigDiscovery ? 'On' : 'Off',
      changed: currentConfigDiscovery !== targetConfigDiscovery,
      activation: 'Idle workers reload automatically; busy turns finish first',
      requiresWorkerReload: true,
      ...(targetConfigDiscovery ? {
        riskNote: 'Inherits ambient ~/.copilot/ MCP servers, plugins, and repo configs (.mcp.json / .vscode/mcp.json). Only open trusted repositories.',
      } : {}),
      settingHash: '#/agents/main/default',
    },
    apply: async () => {
      await host.setConfigDiscoveryEnabled(targetConfigDiscovery);
    },
  });

  // 3. WorkIQ default for NEW shared chats/channels (never rewrites existing shared chats)
  const workiqSnap = host.getWorkiqState();
  const targetWorkiqDefault = presetId === 'aggressive';
  const preservedSharedNote = workiqSnap.sharedExplicitCount > 0
    ? `; ${workiqSnap.sharedExplicitCount} existing shared-chat WorkIQ ${workiqSnap.sharedExplicitCount === 1 ? 'setting' : 'settings'} preserved`
    : '; existing shared chats untouched';
  fields.push({
    item: {
      key: 'workiqDefault',
      label: 'WorkIQ default (new shared chats)',
      scope: 'Bot',
      currentValue: String(workiqSnap.defaultEnabled),
      targetValue: String(targetWorkiqDefault),
      currentLabel: workiqSnap.defaultEnabled ? 'On for new shared chats' : 'Off for new shared chats',
      targetLabel: targetWorkiqDefault ? 'On for new shared chats' : 'Off for new shared chats',
      changed: workiqSnap.defaultEnabled !== targetWorkiqDefault,
      activation: `Applies to newly created shared chats & channels${preservedSharedNote}`,
      requiresWorkerReload: false,
      ...(targetWorkiqDefault ? {
        riskNote: 'New shared group chats and channels will enable WorkIQ by default under your M365 identity (emails, calendar, Teams messages, SharePoint/OneDrive including MIP-labeled content). Existing shared chats keep their saved WorkIQ choices.',
      } : {}),
      settingHash: '#/settings?setting=workiq',
    },
    apply: async () => {
      await host.setWorkiqDefaultForNewShared(targetWorkiqDefault);
    },
  });

  // 4. Owner 1:1 WorkIQ & Copilot Connectors (evaluated ONLY when Owner 1:1 exists)
  if (ownerPersonal) {
    const targetOwnerWorkiq = presetId !== 'strict';
    fields.push({
      item: {
        key: 'ownerWorkiq',
        label: 'WorkIQ MCP',
        scope: 'Owner 1:1',
        currentValue: String(ownerPersonal.workiqEnabled),
        targetValue: String(targetOwnerWorkiq),
        currentLabel: ownerPersonal.workiqEnabled ? 'On' : 'Off',
        targetLabel: targetOwnerWorkiq ? 'On' : 'Off',
        changed: ownerPersonal.workiqEnabled !== targetOwnerWorkiq,
        activation: 'Idle 1:1 worker reloads automatically; busy turns finish first',
        requiresWorkerReload: true,
        settingHash: `#/conversations/${encodeURIComponent(ownerPersonal.scopeId)}`,
      },
      apply: async () => {
        await host.setOwnerPersonalWorkiq(ownerPersonal.scopeId, targetOwnerWorkiq);
      },
    });

    const targetConnectors = presetId !== 'strict';
    fields.push({
      item: {
        key: 'ownerConnectors',
        label: 'GitHub Copilot Connectors',
        scope: 'Owner 1:1',
        currentValue: String(ownerPersonal.connectorsEnabled),
        targetValue: String(targetConnectors),
        currentLabel: ownerPersonal.connectorsEnabled ? 'On' : 'Off',
        targetLabel: targetConnectors ? 'On' : 'Off',
        changed: ownerPersonal.connectorsEnabled !== targetConnectors,
        activation: 'Idle 1:1 worker reloads automatically; busy turns finish first',
        requiresWorkerReload: true,
        settingHash: `#/conversations/${encodeURIComponent(ownerPersonal.scopeId)}`,
      },
      apply: async () => {
        await host.setOwnerPersonalConnectors(ownerPersonal.scopeId, targetConnectors);
      },
    });
  }

  // 5. Built-in plugin default: Browser Use (capability-gated when host supports it)
  if (host.getBrowserUsePluginDefault && host.setBrowserUsePluginDefault) {
    const currentBrowserUse = host.getBrowserUsePluginDefault();
    const targetBrowserUse: BuiltinPluginDefaultScope = presetId === 'strict'
      ? 'off'
      : presetId === 'standard'
        ? 'personal'
        : 'all';
    const pluginScopeLabel: Record<BuiltinPluginDefaultScope, string> = {
      off: 'Off',
      personal: 'Owner 1:1 only',
      all: 'All chats & channels',
    };
    fields.push({
      item: {
        key: 'browserUsePlugin',
        label: 'Browser Use plugin default',
        scope: 'Bot',
        currentValue: currentBrowserUse,
        targetValue: targetBrowserUse,
        currentLabel: pluginScopeLabel[currentBrowserUse],
        targetLabel: pluginScopeLabel[targetBrowserUse],
        changed: currentBrowserUse !== targetBrowserUse,
        activation: 'Idle workers reload automatically; Computer Use stays unchanged',
        requiresWorkerReload: true,
        settingHash: '#/settings?setting=builtin-plugins',
      },
      apply: async () => {
        await host.setBrowserUsePluginDefault!(targetBrowserUse);
      },
    });
  }

  // 6. AI Reply Review (messageChecks)
  const mcStatus = host.getMessageChecksStatus();
  const currentMc = classifyMessageChecksState(mcStatus);
  const targetMc: PresetMessageChecksMode = presetId === 'aggressive' ? 'off' : 'on-retry';
  const mcChanged = currentMc.value !== targetMc;
  const requiresMessageChecksConsent = targetMc === 'on-retry' && mcChanged && !hasValidOnRetryConsent(mcStatus);
  const unsupportedReviewerModel = targetMc === 'on-retry' && mcChanged && mcStatus.reviewerModelUnsupported === true
    ? (mcStatus.reviewerModel ?? 'saved reviewer model')
    : null;
  fields.push({
    item: {
      key: 'messageChecks',
      label: 'AI reply review',
      scope: 'Bot',
      currentValue: currentMc.value,
      targetValue: targetMc,
      currentLabel: currentMc.label,
      targetLabel: targetMc === 'on-retry' ? 'On + auto-retry' : 'Off',
      changed: mcChanged,
      activation: 'Live policy (applies to eligible shared chats; Owner 1:1 stays exempt)',
      requiresWorkerReload: false,
      ...(unsupportedReviewerModel ? {
        riskNote: `Saved Reviewer model "${unsupportedReviewerModel}" is not supported by the current allowlist. Update or clear it under Settings > AI reply review before applying this preset.`,
      } : targetMc === 'off' ? {
        riskNote: 'Disables independent AI safety/privacy review before outbound replies are sent in shared chats and channels.',
      } : requiresMessageChecksConsent ? {
        riskNote: 'Uses an independent reviewer pass with full-history fork context and extra Copilot credits.',
      } : {}),
      settingHash: '#/settings?setting=message-checks',
    },
    apply: async ({ acknowledgeMessageChecksCost }) => {
      const nextConfig: MessageCheckConfig = {
        mode: targetMc === 'on-retry' ? 'on' : 'off',
        ...(targetMc === 'on-retry' ? { retryRejectedOutput: true } : {}),
        ...(mcStatus.reviewerModel ? { reviewerModel: mcStatus.reviewerModel } : {}),
        ...(mcStatus.dailyAuditEnabled !== undefined ? { dailyAuditEnabled: mcStatus.dailyAuditEnabled } : {}),
        ...(mcStatus.dailyAuditTime ? { dailyAuditTime: mcStatus.dailyAuditTime } : {}),
        ...(mcStatus.dailyAuditModel ? { dailyAuditModel: mcStatus.dailyAuditModel } : {}),
      };
      await host.setMessageChecks(nextConfig, acknowledgeMessageChecksCost);
    },
  });

  // 7. Message processing
  const currentProcessing = host.getMessageProcessingMode();
  const targetProcessing: GlobalMessageProcessingMode = presetId === 'strict'
    ? 'sequential'
    : presetId === 'standard'
      ? 'steering-guarded'
      : 'steering-open';
  const processingLabel: Record<string, string> = {
    sequential: 'Sequential queue',
    steering: 'Steering (legacy)',
    'steering-guarded': 'Steering · Guarded',
    'steering-open': 'Steering · Open',
    'per-conv': 'Per chat / channel',
  };
  fields.push({
    item: {
      key: 'messageProcessing',
      label: 'New messages during a reply',
      scope: 'Bot',
      currentValue: currentProcessing,
      targetValue: targetProcessing,
      currentLabel: processingLabel[currentProcessing] ?? currentProcessing,
      targetLabel: processingLabel[targetProcessing] ?? targetProcessing,
      changed: currentProcessing !== targetProcessing,
      activation: 'Next incoming message',
      requiresWorkerReload: false,
      ...(targetProcessing === 'steering-open' ? {
        riskNote: 'Allows live mid-turn steering from any eligible participant without guarded queuing.',
      } : {}),
      settingHash: '#/settings?setting=processing',
    },
    apply: async () => {
      await host.setMessageProcessingMode(targetProcessing);
    },
  });

  // 8. Non-owner caller access mode
  const currentAccess = host.getUserAccessMode();
  const targetAccess: UserAccessMode = presetId === 'strict' ? 'allowlist' : 'open';
  const accessLabel: Record<UserAccessMode, string> = {
    allowlist: 'Allow list mode',
    open: 'Block list mode',
  };
  fields.push({
    item: {
      key: 'userAccessMode',
      label: 'Caller access mode',
      scope: 'Bot',
      currentValue: currentAccess,
      targetValue: targetAccess,
      currentLabel: accessLabel[currentAccess],
      targetLabel: accessLabel[targetAccess],
      changed: currentAccess !== targetAccess,
      activation: 'Immediate (existing allow/block entries & per-chat overrides preserved)',
      requiresWorkerReload: false,
      settingHash: '#/users',
    },
    apply: async () => {
      await host.setUserAccessMode(targetAccess);
    },
  });

  // 9. External caller tool policy
  const currentToolsCfg = host.getExternalToolConfig();
  const currentTools = classifyExternalToolLevel(currentToolsCfg);
  const targetTools: 'none' | 'limited' | 'all' = presetId === 'strict'
    ? 'none'
    : presetId === 'standard'
      ? 'limited'
      : 'all';
  const targetToolsLabel: Record<'none' | 'limited' | 'all', string> = {
    none: 'Chat only (no tools)',
    limited: 'Limited (read & edit files, no shell)',
    all: 'All tools (incl. shell)',
  };
  const restartsActiveWorkersOnToolGateFlip = !currentToolsCfg.enabled && currentTools.value !== targetTools;
  fields.push({
    item: {
      key: 'externalToolPolicy',
      label: 'External caller tool policy',
      scope: 'Bot',
      currentValue: currentTools.value,
      targetValue: targetTools,
      currentLabel: currentTools.label,
      targetLabel: targetToolsLabel[targetTools],
      changed: currentTools.value !== targetTools,
      activation: restartsActiveWorkersOnToolGateFlip
        ? 'Requires all conversations to be idle so tool-policy hooks can attach without interrupting turns'
        : 'Immediate (existing per-chat & per-identity overrides preserved)',
      requiresWorkerReload: false,
      restartsActiveWorkers: restartsActiveWorkersOnToolGateFlip,
      ...(targetTools === 'all' ? {
        riskNote: 'Allows non-owner callers to invoke shell/command tools under this host account.',
      } : {}),
      settingHash: '#/users',
    },
    apply: async ({ underRuntimeLock }) => {
      const mode: ExternalToolMode = targetTools === 'limited' ? 'custom' : targetTools;
      const tools = targetTools === 'limited' ? [...EXTERNAL_TOOL_LIMITED_PRESET] : undefined;
      const res = await host.setExternalToolConfig(mode, tools, true, { underRuntimeLock });
      return { restartedForToolGate: res.restartedWorkers };
    },
  });

  // 10. Suggested replies (universal)
  const currentSuggestions = host.getSuggestedActionsMode();
  const targetSuggestions: SuggestedActionsMode = presetId === 'strict' ? 'off' : 'ai';
  const suggestionsLabel: Record<SuggestedActionsMode, string> = {
    off: 'Off',
    at: '@mention only',
    ai: 'AI suggested replies',
  };
  fields.push({
    item: {
      key: 'suggestedActions',
      label: 'Suggested replies',
      scope: 'Bot',
      currentValue: currentSuggestions,
      targetValue: targetSuggestions,
      currentLabel: suggestionsLabel[currentSuggestions],
      targetLabel: suggestionsLabel[targetSuggestions],
      changed: currentSuggestions !== targetSuggestions,
      activation: 'Next turn',
      requiresWorkerReload: false,
      settingHash: '#/settings?setting=suggestions',
    },
    apply: async () => {
      await host.setSuggestedActionsMode(targetSuggestions);
    },
  });

  // 11. Message editing (universal)
  const currentEditing = host.getMessageEditingEnabled();
  const targetEditing = presetId !== 'strict';
  fields.push({
    item: {
      key: 'messageEditing',
      label: 'Edit earlier replies',
      scope: 'Bot',
      currentValue: String(currentEditing),
      targetValue: String(targetEditing),
      currentLabel: currentEditing ? 'On' : 'Off',
      targetLabel: targetEditing ? 'On' : 'Off',
      changed: currentEditing !== targetEditing,
      activation: 'Idle workers reload automatically; busy turns finish first',
      requiresWorkerReload: true,
      settingHash: '#/settings?setting=editing',
    },
    apply: async () => {
      await host.setMessageEditingEnabled(targetEditing);
    },
  });

  // 12. Main-agent task progress card (universal)
  const currentMainTracker = host.getMainAgentTrackerEnabled();
  const targetMainTracker = presetId !== 'strict';
  fields.push({
    item: {
      key: 'mainAgentTracker',
      label: 'Main-agent task cards',
      scope: 'Bot',
      currentValue: String(currentMainTracker),
      targetValue: String(targetMainTracker),
      currentLabel: currentMainTracker ? 'On' : 'Off',
      targetLabel: targetMainTracker ? 'On' : 'Off',
      changed: currentMainTracker !== targetMainTracker,
      activation: 'Next turn',
      requiresWorkerReload: false,
      settingHash: '#/settings?setting=trackers',
    },
    apply: async () => {
      await host.setMainAgentTrackerEnabled(targetMainTracker);
    },
  });

  // 13–16. Capability-gated optional features (omitted when the host does not expose them)
  if (host.getAutoMemoryEnabled && host.setAutoMemoryEnabled) {
    const current = host.getAutoMemoryEnabled();
    const target = presetId !== 'strict';
    fields.push({
      item: {
        key: 'autoMemory',
        label: 'Memory',
        scope: 'Bot',
        currentValue: String(current),
        targetValue: String(target),
        currentLabel: current ? 'On' : 'Off',
        targetLabel: target ? 'On' : 'Off',
        changed: current !== target,
        activation: 'Next turn (saved memory & channel choices preserved)',
        requiresWorkerReload: false,
        settingHash: '#/settings?setting=auto-memory',
      },
      apply: async () => {
        await host.setAutoMemoryEnabled!(target);
      },
    });
  }

  if (host.getWorkspaceEnabled && host.setWorkspaceEnabled) {
    const current = host.getWorkspaceEnabled();
    const target = presetId !== 'strict';
    fields.push({
      item: {
        key: 'workspace',
        label: 'Workspace (channel files & Wiki)',
        scope: 'Bot',
        currentValue: String(current),
        targetValue: String(target),
        currentLabel: current ? 'On' : 'Off',
        targetLabel: target ? 'On' : 'Off',
        changed: current !== target,
        activation: 'Immediate off; idle workers reload to load file tools',
        requiresWorkerReload: target,
        settingHash: '#/settings?setting=workspace',
      },
      apply: async () => {
        await host.setWorkspaceEnabled!(target);
      },
    });
  }

  if (host.getLocalHistoryEnabled && host.setLocalHistoryEnabled) {
    const current = host.getLocalHistoryEnabled();
    const target = presetId !== 'strict';
    fields.push({
      item: {
        key: 'localHistory',
        label: 'Local chat history',
        scope: 'Bot',
        currentValue: String(current),
        targetValue: String(target),
        currentLabel: current ? 'On' : 'Off',
        targetLabel: target ? 'On' : 'Off',
        changed: current !== target,
        activation: 'Next turn',
        requiresWorkerReload: false,
        settingHash: '#/settings?setting=local-history',
      },
      apply: async () => {
        await host.setLocalHistoryEnabled!(target);
      },
    });
  }

  if (host.getPersonalForkEnabled && host.setPersonalForkEnabled) {
    const current = host.getPersonalForkEnabled();
    const target = presetId === 'aggressive';
    fields.push({
      item: {
        key: 'personalFork',
        label: 'Personal task handoff',
        scope: 'Bot',
        currentValue: String(current),
        targetValue: String(target),
        currentLabel: current ? 'On' : 'Off',
        targetLabel: target ? 'On' : 'Off',
        changed: current !== target,
        activation: 'Immediate',
        requiresWorkerReload: false,
        settingHash: '#/settings?setting=handoff',
      },
      apply: async () => {
        await host.setPersonalForkEnabled!(target);
      },
    });
  }

  return {
    fields,
    ownerPersonal,
    requiresMessageChecksConsent,
    requiresConfigDiscoveryNotice: configDiscoveryTurningOn,
    restartsActiveWorkersOnToolGateFlip,
    unsupportedReviewerModel,
  };
}

function computeSnapshotDigest(presets: readonly SettingsPresetSummary[], ownerPersonalObserved: boolean, sharedWorkiqExplicitCount: number): string {
  const canonical = {
    ownerPersonalObserved,
    sharedWorkiqExplicitCount,
    presets: presets.map((p) => ({
      id: p.id,
      requiresMessageChecksConsent: p.requiresMessageChecksConsent,
      requiresAggressiveRiskConsent: p.requiresAggressiveRiskConsent,
      restartsActiveWorkersOnToolGateFlip: p.restartsActiveWorkersOnToolGateFlip,
      unsupportedReviewerModel: p.unsupportedReviewerModel,
      changes: p.changes.map((c) => [c.key, c.currentValue, c.targetValue]),
      unchanged: p.unchanged.map((u) => [u.key, u.currentValue]),
    })),
  };
  return createHash('sha256').update(JSON.stringify(canonical)).digest('hex');
}

export function computeSettingsPresetsStatus(host: SettingsPresetsHost): SettingsPresetsStatus {
  const ownerPersonal = host.getOwnerPersonalState();
  const workiqSnap = host.getWorkiqState();
  const presets: SettingsPresetSummary[] = PRESET_META.map((meta) => {
    const evaluated = buildFieldEvaluations(host, meta.id);
    const changes = evaluated.fields.filter((f) => f.item.changed).map((f) => f.item);
    const unchanged = evaluated.fields.filter((f) => !f.item.changed).map((f) => f.item);
    // Every nonempty Aggressive apply (initial apply OR reset of any drifted field) requires explicit risk consent.
    const requiresAggressiveRiskConsent = meta.id === 'aggressive' && changes.length > 0;
    return {
      ...meta,
      diffCount: changes.length,
      changes,
      unchanged,
      requiresMessageChecksConsent: evaluated.requiresMessageChecksConsent,
      requiresAggressiveRiskConsent,
      requiresConfigDiscoveryNotice: evaluated.requiresConfigDiscoveryNotice,
      restartsActiveWorkersOnToolGateFlip: evaluated.restartsActiveWorkersOnToolGateFlip,
      unsupportedReviewerModel: evaluated.unsupportedReviewerModel,
      workerReloadNeeded: changes.some((c) => c.requiresWorkerReload),
    };
  });

  // Tie-break preference when diffCounts are equal: standard > strict > aggressive
  const tieOrder: Record<SettingsPresetId, number> = { standard: 0, strict: 1, aggressive: 2 };
  const sorted = [...presets].sort((a, b) => a.diffCount - b.diffCount || tieOrder[a.id] - tieOrder[b.id]);
  const closest = sorted[0]!;
  const matched = closest.diffCount === 0 ? closest : null;
  const unavailableFields = ownerPersonal === null
    ? ['Owner 1:1 WorkIQ MCP', 'Owner 1:1 GitHub Copilot Connectors']
    : [];

  return {
    snapshotDigest: computeSnapshotDigest(presets, ownerPersonal !== null, workiqSnap.sharedExplicitCount),
    alignment: {
      status: matched ? 'matched' : 'custom',
      matchedPresetId: matched ? matched.id : null,
      closestPresetId: closest.id,
      overrideCount: closest.diffCount,
      overrides: closest.changes,
    },
    ownerPersonalObserved: ownerPersonal !== null,
    ownerPersonalScopeId: ownerPersonal?.scopeId ?? null,
    sharedWorkiqExplicitCount: workiqSnap.sharedExplicitCount,
    unavailableFields,
    activeWorkersCount: host.getActiveWorkersCount(),
    hasBusyOrQueuedWorkers: host.hasBusyOrQueuedWorkers(),
    unchangedGuardrails: [...UNCHANGED_GUARDRAILS],
    presets,
  };
}

export async function applySettingsPreset(
  host: SettingsPresetsHost,
  request: SettingsPresetApplyRequest,
): Promise<SettingsPresetApplyResult> {
  const parsed = SettingsPresetApplySchema.parse(request);

  const runValidatedApply = async (underRuntimeLock: boolean) => {
    const liveStatus = computeSettingsPresetsStatus(host);
    if (liveStatus.snapshotDigest !== parsed.expectedSnapshotDigest) {
      throw new SettingsPresetConflictError(
        'STALE_PREVIEW',
        'Settings changed since this preview was loaded. Review the updated diff before applying.',
        liveStatus,
      );
    }

    const evaluated = buildFieldEvaluations(host, parsed.presetId);
    const changedFields = evaluated.fields.filter((f) => f.item.changed);
    const requiresAggressiveRiskConsent = parsed.presetId === 'aggressive' && changedFields.length > 0;

    if (evaluated.unsupportedReviewerModel) {
      throw new SettingsPresetConflictError(
        'UNSUPPORTED_REVIEWER_MODEL',
        `Saved AI reply review model "${evaluated.unsupportedReviewerModel}" is not supported. Update or clear the Reviewer model under Settings > AI reply review first, then re-apply this preset. No settings were changed.`,
        liveStatus,
      );
    }
    if (evaluated.requiresMessageChecksConsent && parsed.acknowledgeMessageChecksCost !== true) {
      throw new SettingsPresetConsentError(
        'MESSAGE_CHECKS_CONSENT_REQUIRED',
        'Enabling AI reply review with auto-retry requires explicit processing and additional Copilot credit consent.',
      );
    }
    if (requiresAggressiveRiskConsent && parsed.acknowledgeAggressiveRisk !== true) {
      throw new SettingsPresetConsentError(
        'AGGRESSIVE_RISK_CONSENT_REQUIRED',
        'Applying Aggressive / Max Efficiency requires explicit confirmation of the security and autonomy trade-offs.',
      );
    }

    // If flipping externalToolPolicy off -> on without a runtime lock wrapper, still fail closed before any write.
    if (!underRuntimeLock && evaluated.restartsActiveWorkersOnToolGateFlip && host.hasBusyOrQueuedWorkers()) {
      throw new SettingsPresetConflictError(
        'ACTIVE_TURNS_IN_PROGRESS',
        'Cannot enable caller-based external tool permissions while replies are in progress or queued. Wait for active turns to finish and try again; no settings were changed.',
        liveStatus,
      );
    }

    // Apply externalToolPolicy LAST when flipping off -> on so resumed idle workers pick up all other saved settings.
    const orderedFields = evaluated.restartsActiveWorkersOnToolGateFlip
      ? [
          ...changedFields.filter((f) => f.item.key !== 'externalToolPolicy'),
          ...changedFields.filter((f) => f.item.key === 'externalToolPolicy'),
        ]
      : changedFields;

    const appliedFields: string[] = [];
    let restartedForToolGate = 0;
    let needsWorkerReload = false;
    let agentModeChanged = false;

    for (const field of orderedFields) {
      const res = await field.apply({
        acknowledgeMessageChecksCost: parsed.acknowledgeMessageChecksCost === true,
        underRuntimeLock,
      });
      if (res && typeof res.restartedForToolGate === 'number') {
        restartedForToolGate += res.restartedForToolGate;
      }
      appliedFields.push(field.item.key);
      if (field.item.requiresWorkerReload) needsWorkerReload = true;
      if (field.item.key === 'agentMode') agentModeChanged = true;
    }

    return {
      appliedFields,
      restartedForToolGate,
      needsWorkerReload: !underRuntimeLock && needsWorkerReload,
      agentModeChanged,
    };
  };

  // Reserve the global lifecycle admission boundary BEFORE any write when enabling tool policy from off.
  const preEvaluated = buildFieldEvaluations(host, parsed.presetId);
  const outcome = preEvaluated.restartsActiveWorkersOnToolGateFlip && host.runWhileIdleForToolGate
    ? await host.runWhileIdleForToolGate(
        () => runValidatedApply(true),
        () => new SettingsPresetConflictError(
          'ACTIVE_TURNS_IN_PROGRESS',
          'Cannot enable caller-based external tool permissions while replies are in progress or queued. Wait for active turns to finish and try again; no settings were changed.',
          computeSettingsPresetsStatus(host),
        ),
      )
    : await runValidatedApply(false);

  let reloadedIdleWorkers = 0;
  let deferredBusyWorkers = 0;
  if (outcome.needsWorkerReload && outcome.appliedFields.length > 0) {
    const reload = await host.reloadIdleWorkers({ preserveMode: !outcome.agentModeChanged });
    reloadedIdleWorkers = reload.reloaded;
    deferredBusyWorkers = reload.deferredBusy;
  }

  return {
    ok: true,
    presetId: parsed.presetId,
    appliedCount: outcome.appliedFields.length,
    appliedFields: outcome.appliedFields,
    reloadedIdleWorkers,
    deferredBusyWorkers,
    restartedForToolGate: outcome.restartedForToolGate,
    status: computeSettingsPresetsStatus(host),
  };
}
