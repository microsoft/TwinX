// Copyright (c) Microsoft Corporation.
// Licensed under the MIT License.

import { z } from 'zod';
import { EXTERNAL_TOOL_LIMITED_PRESET } from './agent/guardrail-setup-card.js';
import type { ExternalToolConfig } from './agent/external-tool-gate.js';
import {
  resolveSandboxPolicy,
  type SandboxHostReadiness,
  type SandboxOverride,
} from './agent/sandbox.js';

export const SecurityModeIdSchema = z.enum(['sandbox', 'recommended', 'all-up']);
export type SecurityModeId = z.infer<typeof SecurityModeIdSchema>;
export type SecuritySliderStop = SecurityModeId | 'custom';

export const CustomSecurityDraftSchema = z.object({
  sandbox: z.boolean(),
  enableConfigDiscovery: z.boolean(),
  sharedWorkiq: z.boolean(),
  externalTools: z.enum(['none', 'limited', 'all', 'keep']),
  aiReplyCheck: z.enum(['off', 'on', 'on-retry', 'keep']),
}).strict();
export type CustomSecurityDraft = z.infer<typeof CustomSecurityDraftSchema>;

export const SecurityModeApplySchema = z.union([
  z.object({
    modeId: SecurityModeIdSchema,
    acknowledgeMessageChecksCost: z.boolean().optional(),
    acknowledgeAllUpRisk: z.boolean().optional(),
  }).strict(),
  z.object({
    custom: CustomSecurityDraftSchema,
    acknowledgeMessageChecksCost: z.boolean().optional(),
    acknowledgeAllUpRisk: z.boolean().optional(),
  }).strict(),
]);
export type SecurityModeApplyRequest = z.infer<typeof SecurityModeApplySchema>;

export const SANDBOX_MODE_OVERRIDE: SandboxOverride = {
  enabled: true,
  userPolicy: {
    network: {
      allowOutbound: false,
      allowLocalNetwork: false,
    },
  },
  sandboxMcpServers: true,
  allowBypass: false,
  failIfUnavailable: true,
};

export const RECOMMENDED_LIMITED_TOOLS: readonly string[] = [...EXTERNAL_TOOL_LIMITED_PRESET];

export type SecurityLockCapability =
  | 'workiq'
  | 'copilotConnectors'
  | 'enableConfigDiscovery'
  | 'browser-use'
  | 'computer-use';

export class SecurityLockedBySandboxError extends Error {
  readonly code = 'LOCKED_BY_SANDBOX' as const;
  readonly httpStatus = 409;
  constructor(
    readonly capability: SecurityLockCapability,
    readonly scope: 'bot' | 'space',
    message?: string,
  ) {
    super(
      message
      ?? `Cannot enable ${capability} while OS Sandbox is active (${scope === 'bot' ? 'bot-wide' : 'this space'}). Switch out of Sandbox first.`,
    );
    this.name = 'SecurityLockedBySandboxError';
  }
}

export class SecurityModeConsentError extends Error {
  readonly code = 'CONSENT_REQUIRED' as const;
  readonly httpStatus = 400;
  constructor(
    readonly missing: 'messageChecksCost' | 'allUpRisk',
    message: string,
  ) {
    super(message);
    this.name = 'SecurityModeConsentError';
  }
}

export class SecurityModeBusyError extends Error {
  readonly code = 'CONVERSATION_BUSY' as const;
  readonly httpStatus = 409;
  constructor(message = 'Wait for active turns to finish before changing Security Mode.') {
    super(message);
    this.name = 'SecurityModeBusyError';
  }
}

export function isBotSandboxEnabled(sandbox?: SandboxOverride): boolean {
  return resolveSandboxPolicy(sandbox)?.config.enabled === true;
}

export function isStrictSandboxOverride(sandbox?: SandboxOverride): boolean {
  if (!isBotSandboxEnabled(sandbox)) return false;
  const resolved = resolveSandboxPolicy(sandbox);
  if (!resolved || resolved.config.enabled !== true) return false;
  if (resolved.failIfUnavailable !== true) return false;
  if (resolved.config.sandboxMcpServers !== true) return false;
  if (resolved.config.allowBypass !== false) return false;
  if (resolved.config.userPolicy?.network?.allowOutbound !== false) return false;
  if (resolved.config.userPolicy?.network?.allowLocalNetwork !== false) return false;
  return true;
}

export function isSpaceSandboxEnabled(
  sandbox: SandboxOverride | undefined,
  scope: { conversationId: string; scopeId?: string },
): boolean {
  return resolveSandboxPolicy(sandbox, scope)?.config.enabled === true;
}

export type ExternalToolsBucket = 'none' | 'limited' | 'all' | 'custom' | 'disabled';
export type AiReplyCheckBucket = 'on-retry' | 'on' | 'per-conv' | 'off';

export interface LiveExternalToolPolicy {
  enabled: boolean;
  config: ExternalToolConfig;
}

export interface LiveSecurityInputs {
  sandbox?: SandboxOverride;
  enableConfigDiscovery: boolean;
  autoEnabledBuiltinMcp: readonly string[];
  /** Actual Owner 1:1 WorkIQ posture (strictly opt-in: off unless enabled in Owner 1:1). */
  owner1on1Workiq?: 'on-custom' | 'on-full' | 'off';
  externalTools: LiveExternalToolPolicy;
  aiReplyCheck: {
    mode: 'off' | 'on' | 'per-conv';
    retryRejectedOutput?: boolean;
    hasValidConsent: boolean;
    canApplyOnWithoutConsent: boolean;
    canApplyOnRetryWithoutConsent: boolean;
    defaultedFromDogfood?: boolean;
  };
  hostReadiness: SandboxHostReadiness;
  hasBusyOrQueuedWorkers: boolean;
}

export interface ComparisonRow {
  key: 'sandbox' | 'configDiscovery' | 'workiq' | 'externalTools' | 'aiReplyCheck';
  label: string;
  current1on1: string;
  currentShared: string;
  target1on1: string;
  targetShared: string;
  changed1on1: boolean;
  changedShared: boolean;
}

export interface SecurityModeOption {
  id: SecurityModeId;
  label: string;
  rows: ComparisonRow[];
  changeCount: number;
  requiresMessageChecksConsent: boolean;
  requiresAllUpRiskConsent: boolean;
}

export interface SecurityModeStatus {
  currentMode: SecuritySliderStop;
  matchedModeId: SecurityModeId | null;
  sandboxActive: boolean;
  owner1on1Workiq: 'on-custom' | 'on-full' | 'off';
  effectiveExternalTools: ExternalToolsBucket;
  effectiveAiReplyCheck: AiReplyCheckBucket;
  hostReadiness: SandboxHostReadiness;
  hasBusyOrQueuedWorkers: boolean;
  currentDraft: CustomSecurityDraft;
  aiConsentFlags: {
    canApplyOnWithoutConsent: boolean;
    canApplyOnRetryWithoutConsent: boolean;
  };
  modes: SecurityModeOption[];
}

function sameStringSet(a: readonly string[], b: readonly string[]): boolean {
  const sa = new Set(a);
  const sb = new Set(b);
  if (sa.size !== sb.size) return false;
  for (const item of sa) if (!sb.has(item)) return false;
  return true;
}

export function classifyExternalTools(input: LiveExternalToolPolicy): ExternalToolsBucket {
  if (!input.enabled) return 'disabled';
  if (input.config.mode === 'none') return 'none';
  if (input.config.mode === 'all') return 'all';
  if (input.config.mode === 'custom' && sameStringSet(input.config.tools, RECOMMENDED_LIMITED_TOOLS)) {
    return 'limited';
  }
  return 'custom';
}

export function classifyAiReplyCheck(ai: LiveSecurityInputs['aiReplyCheck']): AiReplyCheckBucket {
  if (ai.mode === 'off') return 'off';
  if (ai.mode === 'per-conv') return 'per-conv';
  return ai.retryRejectedOutput === true ? 'on-retry' : 'on';
}

function externalToolsLabel(bucket: ExternalToolsBucket): string {
  switch (bucket) {
    case 'none': return 'Chat only';
    case 'limited': return 'Limited';
    case 'all': return 'All tools';
    case 'disabled': return 'Gate off';
    default: return 'Custom';
  }
}

function aiReplyCheckLabel(bucket: AiReplyCheckBucket): string {
  switch (bucket) {
    case 'on-retry': return 'On (retry)';
    case 'on': return 'On';
    case 'per-conv': return 'Per-chat';
    default: return 'Off';
  }
}

interface ModeCells {
  sandbox: [string, string];
  configDiscovery: [string, string];
  workiq: [string, string];
  externalTools: [string, string];
  aiReplyCheck: [string, string];
}

function ownerWorkiqLabel(state: LiveSecurityInputs['owner1on1Workiq']): string {
  switch (state) {
    case 'on-full': return 'On';
    case 'on-custom': return 'On (custom)';
    default: return 'Off';
  }
}

function currentCells(input: LiveSecurityInputs): ModeCells {
  const sbOn = isBotSandboxEnabled(input.sandbox);
  const sbStrict = isStrictSandboxOverride(input.sandbox);
  const sbText = sbOn ? (sbStrict ? 'On' : 'On (custom)') : 'Off';
  const sharedWorkiq = input.autoEnabledBuiltinMcp.includes('workiq');
  const extBucket = classifyExternalTools(input.externalTools);
  const raiBucket = classifyAiReplyCheck(input.aiReplyCheck);

  return {
    sandbox: [sbText, sbText],
    configDiscovery: sbOn
      ? ['Locked Off', 'Locked Off']
      : [input.enableConfigDiscovery ? 'On' : 'Off', input.enableConfigDiscovery ? 'On' : 'Off'],
    workiq: sbOn
      ? ['Locked Off', 'Locked Off']
      : [ownerWorkiqLabel(input.owner1on1Workiq), sharedWorkiq ? 'On' : 'Off'],
    externalTools: ['—', externalToolsLabel(extBucket)],
    aiReplyCheck: ['Exempt', aiReplyCheckLabel(raiBucket)],
  };
}

function targetCells(
  modeId: SecurityModeId,
  owner1on1Workiq: LiveSecurityInputs['owner1on1Workiq'],
): ModeCells {
  if (modeId === 'sandbox') {
    return {
      sandbox: ['On', 'On'],
      configDiscovery: ['Locked Off', 'Locked Off'],
      workiq: ['Locked Off', 'Locked Off'],
      externalTools: ['—', 'Chat only'],
      aiReplyCheck: ['Exempt', 'On (retry)'],
    };
  }
  const preservedOwner = ownerWorkiqLabel(owner1on1Workiq);
  if (modeId === 'recommended') {
    return {
      sandbox: ['Off', 'Off'],
      configDiscovery: ['On', 'On'],
      workiq: [preservedOwner, 'Off'],
      externalTools: ['—', 'Limited'],
      aiReplyCheck: ['Exempt', 'On (retry)'],
    };
  }
  return {
    sandbox: ['Off', 'Off'],
    configDiscovery: ['On', 'On'],
    workiq: [preservedOwner, 'On'],
    externalTools: ['—', 'All tools'],
    aiReplyCheck: ['Exempt', 'Off'],
  };
}

const ROW_META: ReadonlyArray<{ key: ComparisonRow['key']; label: string }> = [
  { key: 'sandbox', label: 'OS Sandbox' },
  { key: 'configDiscovery', label: 'Config Discovery' },
  { key: 'workiq', label: 'WorkIQ' },
  { key: 'externalTools', label: 'External Tools' },
  { key: 'aiReplyCheck', label: 'AI Reply Check' },
];

export function matchSecurityMode(input: LiveSecurityInputs): SecurityModeId | null {
  const sbOn = isBotSandboxEnabled(input.sandbox);
  const sbStrict = isStrictSandboxOverride(input.sandbox);
  const sharedWorkiq = input.autoEnabledBuiltinMcp.includes('workiq');
  const extBucket = classifyExternalTools(input.externalTools);
  const raiBucket = classifyAiReplyCheck(input.aiReplyCheck);

  if (
    sbStrict
    && !input.enableConfigDiscovery
    && extBucket === 'none'
    && raiBucket === 'on-retry'
  ) {
    return 'sandbox';
  }
  if (
    !sbOn
    && input.enableConfigDiscovery
    && !sharedWorkiq
    && extBucket === 'limited'
    && raiBucket === 'on-retry'
  ) {
    return 'recommended';
  }
  if (
    !sbOn
    && input.enableConfigDiscovery
    && sharedWorkiq
    && extBucket === 'all'
    && raiBucket === 'off'
  ) {
    return 'all-up';
  }
  return null;
}

const MODE_LABELS: Record<SecurityModeId, string> = {
  sandbox: 'Sandbox',
  recommended: 'Recommended',
  'all-up': 'All-Up',
};

export function computeSecurityModeStatus(input: LiveSecurityInputs): SecurityModeStatus {
  const matchedModeId = matchSecurityMode(input);
  const cur = currentCells(input);
  const resolvedOwnerWorkiq: SecurityModeStatus['owner1on1Workiq'] = input.owner1on1Workiq ?? 'off';
  const modes: SecurityModeOption[] = (['sandbox', 'recommended', 'all-up'] as const).map((id) => {
    const tgt = targetCells(id, resolvedOwnerWorkiq);
    const rows: ComparisonRow[] = ROW_META.map(({ key, label }) => {
      const [c1, cs] = cur[key];
      const [t1, ts] = tgt[key];
      return {
        key,
        label,
        current1on1: c1,
        currentShared: cs,
        target1on1: t1,
        targetShared: ts,
        changed1on1: c1 !== t1,
        changedShared: cs !== ts,
      };
    });
    const changeCount = rows.filter((r) => r.changed1on1 || r.changedShared).length;
    return {
      id,
      label: MODE_LABELS[id],
      rows,
      changeCount,
      requiresMessageChecksConsent: false,
      requiresAllUpRiskConsent: id === 'all-up' && matchedModeId !== 'all-up',
    };
  });

  const sbOn = isBotSandboxEnabled(input.sandbox);
  const extBucket = classifyExternalTools(input.externalTools);
  const raiBucket = classifyAiReplyCheck(input.aiReplyCheck);
  const currentDraft: CustomSecurityDraft = {
    sandbox: sbOn,
    enableConfigDiscovery: sbOn ? false : input.enableConfigDiscovery,
    sharedWorkiq: sbOn ? false : input.autoEnabledBuiltinMcp.includes('workiq'),
    externalTools: extBucket === 'none' || extBucket === 'limited' || extBucket === 'all' ? extBucket : 'keep',
    aiReplyCheck: raiBucket === 'off' || raiBucket === 'on' || raiBucket === 'on-retry' ? raiBucket : 'keep',
  };

  return {
    currentMode: matchedModeId ?? 'custom',
    matchedModeId,
    sandboxActive: sbOn,
    owner1on1Workiq: resolvedOwnerWorkiq,
    effectiveExternalTools: extBucket,
    effectiveAiReplyCheck: raiBucket,
    hostReadiness: input.hostReadiness,
    hasBusyOrQueuedWorkers: input.hasBusyOrQueuedWorkers,
    currentDraft,
    aiConsentFlags: {
      canApplyOnWithoutConsent: input.aiReplyCheck.canApplyOnWithoutConsent,
      canApplyOnRetryWithoutConsent: input.aiReplyCheck.canApplyOnRetryWithoutConsent,
    },
    modes,
  };
}
