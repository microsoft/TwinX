// Copyright (c) Microsoft Corporation.
// Licensed under the MIT License.

import { z } from 'zod';
import { isValidIanaTimeZone } from '../working-hours.js';
import { AAD_OBJECT_ID_PATTERN } from '../repo/global-users.js';
import type { ConversationAgentMode } from '../repo/conversations.js';
import { buildBotMentionSuggestion } from './mention-render.js';

export const GUARDRAIL_SETUP_ACTION = 'guardrailSetup';
export const GUARDRAIL_SETUP_RELAY_CAP = 'guardrail-setup-cards-v1';
export const OWNER_TARGETED_CARDS_RELAY_CAP = 'owner-targeted-cards-v1';
export const DEFAULT_GUARDRAIL_PING_THROTTLE_MS = 10 * 60_000;
export const MAX_INTRO_MESSAGE_LENGTH = 1_000;
const MAX_INTRO_MESSAGE_RAW_LENGTH = 4_000;
const MAX_TRACKED_CARDS = 5;
const DISALLOWED_INTRO_CONTROL_RE = /[\x00-\x08\x0b\x0c\x0e-\x1f\x7f]/;

export const EXTERNAL_TOOL_QUERY_PRESET = [
  'builtin:view', 'builtin:glob', 'builtin:grep', 'builtin:rg', 'builtin:web_fetch',
  'builtin:read_powershell', 'builtin:list_powershell', 'builtin:read_agent', 'builtin:list_agents',
  'custom:conversation_members',
] as const;

export const EXTERNAL_TOOL_LIMITED_PRESET = [
  ...EXTERNAL_TOOL_QUERY_PRESET,
  'builtin:create', 'builtin:edit', 'builtin:apply_patch',
] as const;

export type ToolPolicyPresetChoice = 'off' | 'none' | 'query' | 'limited' | 'all';

export type GuardrailKey =
  | 'aiReplyCheck'
  | 'toolPolicy'
  | 'riskProtection'
  | 'workingHours'
  | 'externalCreditLimit';

export interface GuardrailSetupCardEntry {
  deliveryConversationId: string;
  cardMessageId: string;
  inPersonalChat?: boolean;
  chatThread?: { chatId: string; rootMessageId: string };
  shownGuardrails: GuardrailKey[];
  initialAgentModeChoice?: 'inherit' | 'interactive' | 'autopilot';
  lang: 'en' | 'zh-CN';
}

export interface GuardrailReviewCardState {
  cards: GuardrailSetupCardEntry[];
  lastPublicPingAt?: number;
  decidedAt?: number;
  decision?: 'applied' | 'ignored' | 'ignored_global';
  appliedSummary?: string[];
  introSentAt?: number;
  introMessageId?: string;
}

const cardEntrySchema = z.object({
  deliveryConversationId: z.string().min(1).max(2048),
  cardMessageId: z.string().min(1).max(512),
  inPersonalChat: z.boolean().optional(),
  chatThread: z.object({
    chatId: z.string().min(1).max(2048),
    rootMessageId: z.string().min(1).max(512),
  }).optional(),
  shownGuardrails: z.array(z.enum([
    'aiReplyCheck', 'toolPolicy', 'riskProtection', 'workingHours', 'externalCreditLimit',
  ])),
  initialAgentModeChoice: z.enum(['inherit', 'interactive', 'autopilot']).optional(),
  lang: z.enum(['en', 'zh-CN']).default('en'),
});

const cardStateSchema = z.object({
  cards: z.array(cardEntrySchema).default([]),
  lastPublicPingAt: z.number().int().nonnegative().optional(),
  decidedAt: z.number().int().nonnegative().optional(),
  decision: z.enum(['applied', 'ignored', 'ignored_global']).optional(),
  appliedSummary: z.array(z.string()).optional(),
  introSentAt: z.number().int().nonnegative().optional(),
  introMessageId: z.string().min(1).max(512).optional(),
});

export function parseGuardrailReviewCardState(raw: string | null | undefined): GuardrailReviewCardState {
  if (!raw) return { cards: [] };
  try {
    const parsed = cardStateSchema.safeParse(JSON.parse(raw));
    return parsed.success ? parsed.data : { cards: [] };
  } catch {
    return { cards: [] };
  }
}

export function serializeGuardrailReviewCardState(state: GuardrailReviewCardState): string {
  const trimmed: GuardrailReviewCardState = {
    ...state,
    cards: state.cards.slice(-MAX_TRACKED_CARDS),
  };
  return JSON.stringify(trimmed);
}

export function isGuardrailSetupCardAction(value: unknown): boolean {
  return !!value && typeof value === 'object' && !Array.isArray(value)
    && (value as { action?: unknown }).action === GUARDRAIL_SETUP_ACTION;
}

const guardrailSetupActionSchema = z.object({
  action: z.literal(GUARDRAIL_SETUP_ACTION),
  operation: z.enum(['apply', 'ignore_chat', 'ignore_global']),
  scopeId: z.string().min(1).max(2048),
  conversationId: z.string().min(1).max(2048),
  botAppId: z.string().regex(AAD_OBJECT_ID_PATTERN),
  aiReplyCheck: z.enum(['off', 'per-conv', 'on']).optional(),
  workiqAccess: z.enum(['off', 'on']).optional(),
  channelWorkspaceAccess: z.union([z.literal('true'), z.literal('false'), z.boolean()]).optional(),
  channelMemoryAccess: z.union([z.literal('true'), z.literal('false'), z.boolean()]).optional(),
  userAccessMode: z.enum(['open', 'allowlist']).optional(),
  toolPolicyPreset: z.enum(['off', 'none', 'query', 'limited', 'all']).optional(),
  enableToolPolicy: z.union([z.literal('true'), z.literal('false'), z.boolean()]).optional(),
  enableRiskProtection: z.union([z.literal('true'), z.literal('false'), z.boolean()]).optional(),
  enableWorkingHours: z.union([z.literal('true'), z.literal('false'), z.boolean()]).optional(),
  creditLimitPreset: z.string().max(32).optional(),
  creditLimitCustom: z.string().max(64).optional(),
  agentModeChoice: z.enum(['inherit', 'interactive', 'autopilot']).optional(),
  sendIntroMessage: z.union([z.literal('true'), z.literal('false'), z.boolean()]).optional(),
  introMessageText: z.string().max(MAX_INTRO_MESSAGE_RAW_LENGTH).optional(),
}).passthrough();

export type ParsedGuardrailSetupAction = z.infer<typeof guardrailSetupActionSchema>;

export function parseGuardrailSetupCardAction(value: unknown): ParsedGuardrailSetupAction | null {
  if (!isGuardrailSetupCardAction(value)) return null;
  const parsed = guardrailSetupActionSchema.safeParse(value);
  return parsed.success ? parsed.data : null;
}

export function isToggleChecked(value: 'true' | 'false' | boolean | undefined): boolean {
  return value === true || value === 'true';
}

export interface GuardrailSetupDraftValues {
  aiReplyCheck?: 'off' | 'per-conv' | 'on';
  toolPolicyPreset?: ToolPolicyPresetChoice;
  userAccessMode?: 'open' | 'allowlist';
  enableWorkingHours?: boolean;
  creditLimitPreset?: string;
  creditLimitCustom?: string;
  workiqAccess?: 'off' | 'on';
  channelWorkspaceAccess?: boolean;
  channelMemoryAccess?: boolean;
  agentModeChoice?: 'inherit' | 'interactive' | 'autopilot';
  enableRiskProtection?: boolean;
  sendIntroMessage?: boolean;
  introMessageText?: string;
}

export function draftFromGuardrailAction(parsed: ParsedGuardrailSetupAction): GuardrailSetupDraftValues {
  return {
    ...(parsed.aiReplyCheck !== undefined ? { aiReplyCheck: parsed.aiReplyCheck } : {}),
    ...(parsed.toolPolicyPreset !== undefined ? { toolPolicyPreset: parsed.toolPolicyPreset } : {}),
    ...(parsed.userAccessMode !== undefined ? { userAccessMode: parsed.userAccessMode } : {}),
    ...(parsed.enableWorkingHours !== undefined ? { enableWorkingHours: isToggleChecked(parsed.enableWorkingHours) } : {}),
    ...(parsed.creditLimitPreset !== undefined ? { creditLimitPreset: parsed.creditLimitPreset } : {}),
    ...(parsed.creditLimitCustom !== undefined ? { creditLimitCustom: parsed.creditLimitCustom } : {}),
    ...(parsed.workiqAccess !== undefined ? { workiqAccess: parsed.workiqAccess } : {}),
    ...(parsed.channelWorkspaceAccess !== undefined ? { channelWorkspaceAccess: isToggleChecked(parsed.channelWorkspaceAccess) } : {}),
    ...(parsed.channelMemoryAccess !== undefined ? { channelMemoryAccess: isToggleChecked(parsed.channelMemoryAccess) } : {}),
    ...(parsed.agentModeChoice !== undefined ? { agentModeChoice: parsed.agentModeChoice } : {}),
    ...(parsed.enableRiskProtection !== undefined ? { enableRiskProtection: isToggleChecked(parsed.enableRiskProtection) } : {}),
    ...(parsed.sendIntroMessage !== undefined ? { sendIntroMessage: isToggleChecked(parsed.sendIntroMessage) } : {}),
    ...(parsed.introMessageText !== undefined ? { introMessageText: parsed.introMessageText } : {}),
  };
}

export function resolveHostTimeZone(): string {
  try {
    const tz = Intl.DateTimeFormat().resolvedOptions().timeZone;
    if (isValidIanaTimeZone(tz)) return tz;
  } catch { /* fall back to UTC */ }
  return 'UTC';
}

export function escapeTeamsMentionText(text: string): string {
  return text.replace(/&/g, '&amp;').replace(/</g, '&lt;').replace(/>/g, '&gt;');
}

export function buildDefaultIntroMessage(input: {
  botDisplayName?: string;
  conversationKind: 'groupChat' | 'channel';
}): string {
  const name = input.botDisplayName?.trim() || 'Twin';
  const space = input.conversationKind === 'channel' ? 'channel' : 'group chat';
  return `Hi everyone! I'm ${name}, an AI assistant. In this ${space}, please @mention ${name} so I can see your message and reply — or tap the "@ ${name}" button below.`;
}

export function resolveIntroMessageText(
  raw: string | undefined,
  defaults: { botDisplayName?: string; conversationKind: 'groupChat' | 'channel' },
): { ok: true; text: string } | { ok: false; error: string } {
  const trimmed = (raw ?? '').trim();
  if (!trimmed) {
    return { ok: true, text: buildDefaultIntroMessage(defaults) };
  }
  if (DISALLOWED_INTRO_CONTROL_RE.test(trimmed)) {
    return { ok: false, error: 'Intro message cannot contain control characters.' };
  }
  if (trimmed.length > MAX_INTRO_MESSAGE_LENGTH) {
    return { ok: false, error: `Intro message must be ${MAX_INTRO_MESSAGE_LENGTH} characters or fewer.` };
  }
  return { ok: true, text: trimmed };
}

export function buildSpaceIntroActivity(input: {
  text: string;
  botAppId: string;
  botDisplayName?: string;
}): Record<string, unknown> {
  const displayName = input.botDisplayName?.trim() || 'Twin';
  const suggestedActions = AAD_OBJECT_ID_PATTERN.test(input.botAppId)
    ? buildBotMentionSuggestion(input.botAppId, displayName, [], true)
    : undefined;
  return {
    type: 'message',
    text: input.text,
    textFormat: 'plain',
    ...(suggestedActions ? { suggestedActions } : {}),
  };
}

export function buildGuardrailOwnerReminderActivity(input: {
  ownerOid: string;
  ownerDisplayName?: string;
  lang?: 'en' | 'zh-CN';
  consoleFallback?: boolean;
}): Record<string, unknown> {
  const name = input.ownerDisplayName?.trim() || 'Owner';
  const mention = `<at>${escapeTeamsMentionText(name)}</at>`;
  const zh = input.lang === 'zh-CN';
  const text = input.consoleFallback
    ? zh
      ? `${mention}，请先在 Twin 控制台检查本会话的安全与护栏设置，完成后我将在此响应其他成员。`
      : `${mention}, please review safety & guardrails settings for this chat in the Twin Console before I respond to other members here.`
    : zh
      ? `${mention}，请先查看仅你可见的安全与护栏设置卡，完成后我将在此响应其他成员。`
      : `${mention}, please review the private safety & guardrails setup card before I respond to other members here.`;
  return {
    type: 'message',
    text,
    entities: [{ type: 'mention', text: mention, mentioned: { id: input.ownerOid, name } }],
  };
}

function consoleRouteUrl(consoleBaseUrl: string | undefined, hash: string): string | undefined {
  if (!consoleBaseUrl) return undefined;
  try {
    const url = new URL(consoleBaseUrl);
    url.hash = hash;
    return url.href;
  } catch {
    return undefined;
  }
}

export interface BuildGuardrailSetupCardInput {
  scopeId: string;
  deliveryConversationId: string;
  botAppId: string;
  conversationKind: 'groupChat' | 'channel';
  conversationLabel?: string;
  deliveredInPersonalChat?: boolean;
  unconfigured: GuardrailKey[];
  activeGuardrails?: string[];
  workiqEnabled?: boolean;
  channelWorkspace?: { available: boolean; enabled: boolean };
  channelMemory?: { available: boolean; enabled: boolean };
  userAccessMode?: 'open' | 'allowlist';
  defaultAgentMode?: string;
  currentAgentMode?: ConversationAgentMode | null;
  botDisplayName?: string;
  sendIntroMessage?: boolean;
  introMessageText?: string;
  introEditorVisible?: boolean;
  draft?: GuardrailSetupDraftValues;
  hostTimeZone: string;
  consoleBaseUrl?: string;
  localConsoleUrl?: string;
  lang?: 'en' | 'zh-CN';
  validationError?: string;
}

export function buildGuardrailSetupCard(input: BuildGuardrailSetupCardInput): Record<string, unknown> {
  const spaceLabel = input.conversationKind === 'channel' ? 'channel' : 'group chat';
  const spaceHeading = input.conversationKind === 'channel' ? 'THIS CHANNEL' : 'THIS GROUP CHAT';
  const targetLabel = input.conversationLabel?.trim();
  const titleText = targetLabel
    ? `🛡️ Safety & guardrails · ${targetLabel}`
    : `🛡️ Safety & guardrails (${spaceLabel})`;
  const targetLine = targetLabel
    ? `Target ${spaceLabel}: ${targetLabel}`
    : `Target: New ${spaceLabel}`;
  const subtitle = input.deliveredInPersonalChat
    ? 'Bot added · Others paused until you choose · Your messages continue normally'
    : 'Only you see this card · Others paused until you choose · Your messages continue normally';

  const body: Record<string, unknown>[] = [
    {
      type: 'Container',
      style: 'emphasis',
      bleed: true,
      items: [
        {
          type: 'TextBlock',
          text: titleText,
          weight: 'Bolder',
          size: 'Medium',
          wrap: true,
        },
        {
          type: 'TextBlock',
          text: targetLine,
          color: 'Accent',
          weight: 'Bolder',
          wrap: true,
          spacing: 'Small',
        },
        {
          type: 'TextBlock',
          text: subtitle,
          size: 'Small',
          isSubtle: true,
          wrap: true,
          spacing: 'None',
        },
      ],
    },
  ];

  if (input.validationError) {
    body.push({
      type: 'Container',
      style: 'attention',
      spacing: 'Small',
      items: [{
        type: 'TextBlock',
        text: `⚠️ ${input.validationError}`,
        color: 'Attention',
        weight: 'Bolder',
        wrap: true,
      }],
    });
  }

  // Section 1: Per-chat / per-channel settings
  const draft = input.draft;
  const pickChoice = (candidate: string | undefined, choices: readonly { value: string }[], fallback: string): string => (
    candidate !== undefined && choices.some(c => c.value === candidate) ? candidate : fallback
  );
  const spaceItems: Record<string, unknown>[] = [];
  if (input.unconfigured.includes('aiReplyCheck')) {
    const aiReplyChoices = [
      { title: `Enable for this ${spaceLabel} (recommended)`, value: 'per-conv' },
      { title: 'Enable bot-wide (all eligible chats)', value: 'on' },
      { title: 'Off', value: 'off' },
    ];
    spaceItems.push(
      {
        type: 'Input.ChoiceSet',
        id: 'aiReplyCheck',
        label: 'AI Reply Check (Outbound RAI)',
        style: 'compact',
        value: pickChoice(draft?.aiReplyCheck, aiReplyChoices, 'per-conv'),
        choices: aiReplyChoices,
      },
      {
        type: 'TextBlock',
        text: 'Forks history & authorization records for a separate review pass (uses extra Copilot credits; Apply records processing and cost approval).',
        size: 'Small',
        isSubtle: true,
        wrap: true,
        spacing: 'None',
      },
    );
  }
  if (input.workiqEnabled !== undefined) {
    const workiqChoices = [
      { title: `Off for this ${spaceLabel} (recommended)`, value: 'off' },
      { title: `On for this ${spaceLabel}`, value: 'on' },
    ];
    spaceItems.push({
      type: 'Input.ChoiceSet',
      id: 'workiqAccess',
      label: 'WorkIQ (your M365 emails, files & meetings)',
      style: 'compact',
      spacing: spaceItems.length ? 'Small' : 'None',
      value: pickChoice(draft?.workiqAccess, workiqChoices, input.workiqEnabled ? 'on' : 'off'),
      choices: workiqChoices,
    });
  }
  if (input.conversationKind === 'channel' && input.channelWorkspace?.available) {
    spaceItems.push({
      type: 'Input.Toggle',
      id: 'channelWorkspaceAccess',
      title: 'Channel Workspace (SharePoint files & shared Wiki)',
      valueOn: 'true',
      valueOff: 'false',
      spacing: 'Small',
      value: (draft?.channelWorkspaceAccess ?? input.channelWorkspace.enabled) ? 'true' : 'false',
    });
  }
  if (input.conversationKind === 'channel' && input.channelMemory?.available) {
    spaceItems.push({
      type: 'Input.Toggle',
      id: 'channelMemoryAccess',
      title: 'Channel Memory (learn reusable rules for this channel)',
      valueOn: 'true',
      valueOff: 'false',
      spacing: 'Small',
      value: (draft?.channelMemoryAccess ?? input.channelMemory.enabled) ? 'true' : 'false',
    });
  }
  const resolvedDefaultMode = input.defaultAgentMode?.trim();
  const defaultModeLabel = resolvedDefaultMode === 'autopilot' ? 'Autopilot'
    : resolvedDefaultMode === 'interactive' ? 'Interactive'
      : resolvedDefaultMode === 'plan' ? 'Plan'
        : resolvedDefaultMode === 'shell' ? 'Shell'
          : resolvedDefaultMode || undefined;
  const inheritModeTitle = defaultModeLabel
    ? `Inherit bot default (${defaultModeLabel})`
    : 'Inherit bot default';
  const agentModeChoices = [
    { title: inheritModeTitle, value: 'inherit' },
    { title: `Interactive — step-by-step confirmation (this ${spaceLabel})`, value: 'interactive' },
    { title: `Autopilot — autonomous multi-step execution (this ${spaceLabel})`, value: 'autopilot' },
  ];
  const defaultAgentModeValue = input.currentAgentMode ?? 'inherit';
  const agentModeValue = pickChoice(draft?.agentModeChoice, agentModeChoices, defaultAgentModeValue);
  spaceItems.push(
    {
      type: 'ActionSet',
      spacing: spaceItems.length ? 'Small' : 'None',
      actions: [{
        type: 'Action.ToggleVisibility',
        title: 'Advanced: Agent mode (optional)',
        targetElements: ['agentModeAdvanced'],
      }],
    },
    {
      type: 'Container',
      id: 'agentModeAdvanced',
      isVisible: agentModeValue !== defaultAgentModeValue,
      spacing: 'Small',
      items: [
        {
          type: 'Input.ChoiceSet',
          id: 'agentModeChoice',
          label: `Agent mode (this ${spaceLabel} only)`,
          style: 'compact',
          value: agentModeValue,
          choices: agentModeChoices,
        },
        {
          type: 'TextBlock',
          text: `Applies only to this ${spaceLabel} (never changes bot-wide defaults). Autopilot runs multi-step tool/action sequences without step-by-step confirmation — in shared spaces, allowed non-owners can trigger autonomous execution and higher credit use (still bounded by External Tool Policy, Caller Access Mode, Sandbox, and approval rules).`,
          size: 'Small',
          isSubtle: true,
          wrap: true,
          spacing: 'None',
        },
      ],
    },
  );
  const defaultIntroText = buildDefaultIntroMessage({
    botDisplayName: input.botDisplayName,
    conversationKind: input.conversationKind,
  });
  const introChecked = input.sendIntroMessage ?? draft?.sendIntroMessage ?? false;
  const introDraftText = input.introMessageText ?? draft?.introMessageText;
  const introEdited = introDraftText !== undefined && introDraftText.trim() !== '' && introDraftText.trim() !== defaultIntroText;
  spaceItems.push(
    {
      type: 'Input.Toggle',
      id: 'sendIntroMessage',
      title: `Send an intro & @mention guide to this ${spaceLabel} on Apply`,
      valueOn: 'true',
      valueOff: 'false',
      spacing: 'Small',
      value: introChecked ? 'true' : 'false',
    },
    {
      type: 'ActionSet',
      spacing: 'None',
      actions: [{
        type: 'Action.ToggleVisibility',
        title: 'Preview / edit intro message',
        targetElements: ['introMessageEditor'],
      }],
    },
    {
      type: 'Container',
      id: 'introMessageEditor',
      isVisible: input.introEditorVisible === true || introEdited,
      spacing: 'Small',
      items: [
        {
          type: 'Input.Text',
          id: 'introMessageText',
          label: 'Intro message (leave blank for default)',
          isMultiline: true,
          maxLength: MAX_INTRO_MESSAGE_LENGTH,
          value: introDraftText ?? defaultIntroText,
        },
        {
          type: 'TextBlock',
          text: 'Sent once on Apply with only an @mention shortcut button; never includes private settings.',
          size: 'Small',
          isSubtle: true,
          wrap: true,
          spacing: 'None',
        },
      ],
    },
  );
  if (spaceItems.length > 0) {
    body.push({
      type: 'Container',
      spacing: 'Medium',
      items: [
        {
          type: 'TextBlock',
          text: targetLabel ? `${spaceHeading} · ${targetLabel}` : spaceHeading,
          size: 'Small',
          weight: 'Bolder',
          wrap: true,
        },
        ...spaceItems,
      ],
    });
  }

  // Section 2: Bot-wide guardrails (only unconfigured / open items)
  const botWideItems: Record<string, unknown>[] = [];
  if (input.unconfigured.includes('toolPolicy')) {
    const toolChoices = [
      { title: 'Query — read-only (view/search/web/members, recommended)', value: 'query' },
      { title: 'Limited — query + file create/edit (no shell)', value: 'limited' },
      { title: 'Chat only — no business tools', value: 'none' },
      { title: 'All tools — enable gate for per-user overrides', value: 'all' },
      { title: 'Off — unrestricted', value: 'off' },
    ];
    botWideItems.push({
      type: 'Input.ChoiceSet',
      id: 'toolPolicyPreset',
      label: 'External Tool Policy (owner keeps all tools; gracefully restarts active workers)',
      style: 'compact',
      value: pickChoice(draft?.toolPolicyPreset, toolChoices, 'query'),
      choices: toolChoices,
    });
  }
  if (input.userAccessMode === 'open') {
    const accessChoices = [
      { title: 'Block list — chat members allowed unless blocked', value: 'open' },
      { title: 'Allow list — approve external callers first', value: 'allowlist' },
    ];
    botWideItems.push({
      type: 'Input.ChoiceSet',
      id: 'userAccessMode',
      label: 'Caller Access Mode (live immediately)',
      style: 'compact',
      spacing: botWideItems.length ? 'Small' : 'None',
      value: pickChoice(draft?.userAccessMode, accessChoices, 'open'),
      choices: accessChoices,
    });
  }
  if (input.unconfigured.includes('externalCreditLimit')) {
    const creditChoices = [
      { title: 'No cap', value: 'none' },
      { title: '10,000 credits / mo', value: '10000' },
      { title: '50,000 credits / mo', value: '50000' },
      { title: '100,000 credits / mo', value: '100000' },
      { title: '250,000 credits / mo', value: '250000' },
      { title: '500,000 credits / mo', value: '500000' },
    ];
    botWideItems.push({
      type: 'ColumnSet',
      spacing: botWideItems.length ? 'Small' : 'None',
      columns: [
        {
          type: 'Column',
          width: 'stretch',
          items: [{
            type: 'Input.ChoiceSet',
            id: 'creditLimitPreset',
            label: 'External AI Credit Cap / month (live)',
            style: 'compact',
            value: pickChoice(draft?.creditLimitPreset, creditChoices, 'none'),
            choices: creditChoices,
          }],
        },
        {
          type: 'Column',
          width: 'stretch',
          items: [{
            type: 'Input.Text',
            id: 'creditLimitCustom',
            label: 'Or custom monthly cap',
            placeholder: 'e.g. 200000',
            maxLength: 32,
            ...(draft?.creditLimitCustom ? { value: draft.creditLimitCustom } : {}),
          }],
        },
      ],
    });
  }
  if (input.unconfigured.includes('riskProtection')) {
    botWideItems.push({
      type: 'Input.Toggle',
      id: 'enableRiskProtection',
      title: 'Risk Protection — detect & auto-block risky callers (restarts workers)',
      valueOn: 'true',
      valueOff: 'false',
      spacing: 'Small',
      value: (draft?.enableRiskProtection ?? true) ? 'true' : 'false',
    });
  }
  if (input.unconfigured.includes('workingHours')) {
    botWideItems.push({
      type: 'Input.Toggle',
      id: 'enableWorkingHours',
      title: `Working Hours — Mon–Fri 09:00–18:00 (${input.hostTimeZone}, live; owner exempt)`,
      valueOn: 'true',
      valueOff: 'false',
      spacing: 'Small',
      value: (draft?.enableWorkingHours ?? false) ? 'true' : 'false',
    });
  }
  if (botWideItems.length > 0 || (input.activeGuardrails && input.activeGuardrails.length > 0)) {
    body.push({
      type: 'Container',
      style: 'emphasis',
      separator: true,
      spacing: 'Medium',
      items: [
        {
          type: 'TextBlock',
          text: 'BOT-WIDE GUARDRAILS',
          size: 'Small',
          weight: 'Bolder',
          isSubtle: true,
          wrap: true,
        },
        ...(input.activeGuardrails && input.activeGuardrails.length > 0 ? [{
          type: 'TextBlock',
          text: `✅ Already active: ${input.activeGuardrails.join(' · ')}`,
          size: 'Small',
          isSubtle: true,
          wrap: true,
          spacing: 'Small',
        }] : []),
        ...botWideItems,
      ],
    });
  }

  const baseUrl = input.consoleBaseUrl ?? input.localConsoleUrl;
  const usersUrl = consoleRouteUrl(baseUrl, '#/users');
  const convUrl = consoleRouteUrl(baseUrl, `#/conversations/${encodeURIComponent(input.scopeId)}`);
  body.push({
    type: 'TextBlock',
    text: usersUrl && convUrl
      ? `Fine-tune roles, custom tool lists, 24/7 allowlists & individual caps: [Access & credits](${usersUrl}) · [This ${spaceLabel}](${convUrl})`
      : 'Fine-tune roles, custom tool lists, 24/7 allowlists & individual caps in your Twin Console.',
    size: 'Small',
    isSubtle: true,
    wrap: true,
    spacing: 'Medium',
  });

  const baseData = {
    action: GUARDRAIL_SETUP_ACTION,
    scopeId: input.scopeId,
    conversationId: input.deliveryConversationId,
    botAppId: input.botAppId,
  };

  const actions: Record<string, unknown>[] = [
    {
      type: 'Action.Submit',
      title: 'Apply selected',
      style: 'positive',
      data: { ...baseData, operation: 'apply' },
    },
    {
      type: 'Action.Submit',
      title: `Ignore for this ${spaceLabel}`,
      associatedInputs: 'none',
      data: { ...baseData, operation: 'ignore_chat' },
    },
    {
      type: 'Action.Submit',
      title: "Don't ask again",
      associatedInputs: 'none',
      data: { ...baseData, operation: 'ignore_global' },
    },
  ];

  if (usersUrl) {
    actions.push({
      type: 'Action.OpenUrl',
      title: 'Open Console',
      url: usersUrl,
    });
  }

  return {
    type: 'AdaptiveCard',
    $schema: 'http://adaptivecards.io/schemas/adaptive-card.json',
    version: '1.4',
    lang: input.lang ?? 'en',
    msteams: { width: 'Full' },
    body,
    actions,
  };
}

export interface BuildGuardrailResolvedCardInput {
  conversationKind: 'groupChat' | 'channel';
  conversationLabel?: string;
  scopeId?: string;
  decision: 'applied' | 'ignored' | 'ignored_global';
  appliedSummary: string[];
  consoleBaseUrl?: string;
  localConsoleUrl?: string;
  lang?: 'en' | 'zh-CN';
}

export function buildGuardrailResolvedCard(input: BuildGuardrailResolvedCardInput): Record<string, unknown> {
  const spaceLabel = input.conversationKind === 'channel' ? 'channel' : 'group chat';
  const targetLabel = input.conversationLabel?.trim();
  const targetDesc = targetLabel ? `"${targetLabel}" (${spaceLabel})` : `this ${spaceLabel}`;
  const heading = input.decision === 'applied'
    ? `✅ Guardrails updated — ${targetLabel ? `"${targetLabel}"` : spaceLabel} unlocked`
    : input.decision === 'ignored_global'
      ? '✅ Guardrail prompts disabled for new chats & channels'
      : `✅ Guardrail prompt dismissed for ${targetDesc}`;
  const detail = input.decision === 'applied'
    ? (input.appliedSummary.length
      ? `Applied:\n${input.appliedSummary.map(item => `- ${item}`).join('\n')}`
      : `No changes selected. Subsequent requests from other members and peer bots in ${targetDesc} are now allowed under your active policies.`)
    : input.decision === 'ignored_global'
      ? `${targetLabel ? `"${targetLabel}" (${spaceLabel})` : `This ${spaceLabel}`} is unlocked, and future new group chats/channels will not show this setup card.`
      : `${targetLabel ? `"${targetLabel}" (${spaceLabel})` : `This ${spaceLabel}`} is now unlocked under your active policies.`;
  const baseUrl = input.consoleBaseUrl ?? input.localConsoleUrl;
  const usersUrl = consoleRouteUrl(baseUrl, '#/users');
  const body: Record<string, unknown>[] = [
    { type: 'TextBlock', text: heading, weight: 'Bolder', size: 'Medium', wrap: true },
    { type: 'TextBlock', text: detail, wrap: true, spacing: 'Small' },
    ...(input.decision === 'applied' && input.appliedSummary.length ? [{
      type: 'TextBlock',
      text: `Subsequent requests from other members and peer bots in this ${spaceLabel} are now allowed under your active policies.`,
      size: 'Small',
      isSubtle: true,
      wrap: true,
      spacing: 'Small',
    }] : []),
  ];
  const actions: Record<string, unknown>[] = usersUrl
    ? [{ type: 'Action.OpenUrl', title: 'Open Console', url: usersUrl }]
    : [];
  return {
    type: 'AdaptiveCard',
    $schema: 'http://adaptivecards.io/schemas/adaptive-card.json',
    version: '1.4',
    lang: input.lang ?? 'en',
    msteams: { width: 'Full' },
    body,
    ...(actions.length ? { actions } : {}),
  };
}
