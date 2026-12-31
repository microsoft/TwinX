// Copyright (c) Microsoft Corporation.
// Licensed under the MIT License.

import { z } from 'zod';
import { getLogger } from '../log.js';
import { AAD_OBJECT_ID_PATTERN } from '../repo/global-users.js';
import {
  isPersonalChatScopeId,
  isPersonalTaskConversationId,
  type ConversationAgentMode,
  type ConversationRow,
  type OwnerPersonalSetupState,
  type PersonalChatIdentity,
} from '../repo/conversations.js';
import { isToggleChecked, OWNER_TARGETED_CARDS_RELAY_CAP } from './guardrail-setup-card.js';

const log = getLogger('owner-personal-setup');

export const OWNER_PERSONAL_SETUP_ACTION = 'ownerPersonalSetup';
export const OWNER_PERSONAL_SETUP_RELAY_CAP = 'owner-personal-setup-cards-v1';
const MAX_TRACKED_CARDS = 5;

export type OwnerPersonalSetupOptionKey = 'workiq' | 'copilotConnectors' | 'autopilot';
export type OwnerPersonalSetupTrigger = 'bot_added' | 'console_enable' | 'command_enable' | 'owner_message';
export type OwnerPersonalSetupWorkerReload = 'reloaded' | 'deferred_busy' | 'not_loaded' | 'not_needed';

export interface OwnerPersonalSetupCardEntry {
  deliveryConversationId: string;
  cardMessageId: string;
  shownOptions: OwnerPersonalSetupOptionKey[];
  lang: 'en' | 'zh-CN';
}

export interface OwnerPersonalSetupCardState {
  cards: OwnerPersonalSetupCardEntry[];
  decidedAt?: number;
  decision?: 'applied' | 'ignored';
  appliedSummary?: string[];
  connectorsNeedsConfigDiscovery?: boolean;
  workerReload?: OwnerPersonalSetupWorkerReload;
}

const cardEntrySchema = z.object({
  deliveryConversationId: z.string().min(1).max(2048),
  cardMessageId: z.string().min(1).max(512),
  shownOptions: z.array(z.enum(['workiq', 'copilotConnectors', 'autopilot'])),
  lang: z.enum(['en', 'zh-CN']).default('en'),
});

const cardStateSchema = z.object({
  cards: z.array(cardEntrySchema).default([]),
  decidedAt: z.number().int().nonnegative().optional(),
  decision: z.enum(['applied', 'ignored']).optional(),
  appliedSummary: z.array(z.string()).optional(),
  connectorsNeedsConfigDiscovery: z.boolean().optional(),
  workerReload: z.enum(['reloaded', 'deferred_busy', 'not_loaded', 'not_needed']).optional(),
});

export function parseOwnerPersonalSetupCardState(raw: string | null | undefined): OwnerPersonalSetupCardState {
  if (!raw) return { cards: [] };
  try {
    const parsed = cardStateSchema.safeParse(JSON.parse(raw));
    return parsed.success ? parsed.data : { cards: [] };
  } catch {
    return { cards: [] };
  }
}

export function serializeOwnerPersonalSetupCardState(state: OwnerPersonalSetupCardState): string {
  const trimmed: OwnerPersonalSetupCardState = {
    ...state,
    cards: state.cards.slice(-MAX_TRACKED_CARDS),
  };
  return JSON.stringify(trimmed);
}

export function isOwnerPersonalSetupCardAction(value: unknown): boolean {
  return !!value && typeof value === 'object' && !Array.isArray(value)
    && (value as { action?: unknown }).action === OWNER_PERSONAL_SETUP_ACTION;
}

const ownerPersonalSetupActionSchema = z.object({
  action: z.literal(OWNER_PERSONAL_SETUP_ACTION),
  operation: z.enum(['apply', 'keep_defaults']),
  scopeId: z.string().min(1).max(2048),
  conversationId: z.string().min(1).max(2048),
  botAppId: z.string().regex(AAD_OBJECT_ID_PATTERN),
  enableWorkiq: z.union([z.literal('true'), z.literal('false'), z.boolean()]).optional(),
  enableCopilotConnectors: z.union([z.literal('true'), z.literal('false'), z.boolean()]).optional(),
  enableAutopilot: z.union([z.literal('true'), z.literal('false'), z.boolean()]).optional(),
}).passthrough();

export type ParsedOwnerPersonalSetupAction = z.infer<typeof ownerPersonalSetupActionSchema>;

export function parseOwnerPersonalSetupCardAction(value: unknown): ParsedOwnerPersonalSetupAction | null {
  if (!isOwnerPersonalSetupCardAction(value)) return null;
  const parsed = ownerPersonalSetupActionSchema.safeParse(value);
  return parsed.success ? parsed.data : null;
}

export function listEligibleOwnerPersonalSetupOptions(input: {
  workiqEnabled: boolean;
  copilotConnectorsEnabled: boolean;
  effectiveAgentMode?: string;
  sandboxActive?: boolean;
}): OwnerPersonalSetupOptionKey[] {
  const eligible: OwnerPersonalSetupOptionKey[] = [];
  if (!input.sandboxActive && !input.workiqEnabled) eligible.push('workiq');
  if (!input.sandboxActive && !input.copilotConnectorsEnabled) eligible.push('copilotConnectors');
  if (input.effectiveAgentMode === 'interactive') eligible.push('autopilot');
  return eligible;
}

function consoleRouteUrl(consoleBaseUrl: string | undefined, hash: string): string | undefined {
  if (!consoleBaseUrl) return undefined;
  try {
    const url = new URL(consoleBaseUrl);
    if (url.protocol !== 'http:' && url.protocol !== 'https:') return undefined;
    url.hash = hash;
    return url.href;
  } catch {
    return undefined;
  }
}

export interface BuildOwnerPersonalSetupCardInput {
  scopeId: string;
  deliveryConversationId: string;
  botAppId: string;
  shownOptions: OwnerPersonalSetupOptionKey[];
  configDiscoveryEnabled: boolean;
  sandboxActive?: boolean;
  agentMode?: string;
  consoleBaseUrl?: string;
  lang?: 'en' | 'zh-CN';
}

export function buildOwnerPersonalSetupCard(input: BuildOwnerPersonalSetupCardInput): Record<string, unknown> {
  const shown = new Set<OwnerPersonalSetupOptionKey>(input.shownOptions);
  const convUrl = consoleRouteUrl(input.consoleBaseUrl, `#/conversations/${encodeURIComponent(input.scopeId)}`);
  const securityUrl = consoleRouteUrl(input.consoleBaseUrl, '#/settings?section=security');

  const body: Record<string, unknown>[] = [
    {
      type: 'Container',
      style: 'emphasis',
      bleed: true,
      items: [
        {
          type: 'TextBlock',
          text: '✨ Quick setup · Your 1:1 chat',
          weight: 'Bolder',
          size: 'Medium',
          wrap: true,
        },
        {
          type: 'TextBlock',
          text: 'Optional 1:1 settings · All switches start off · Your messages are never blocked',
          size: 'Small',
          isSubtle: true,
          wrap: true,
          spacing: 'None',
        },
      ],
    },
    {
      type: 'TextBlock',
      text: 'Choose any optional settings to enable for **this 1:1 chat only**. Clicking **Keep defaults** leaves your current settings unchanged.',
      wrap: true,
      spacing: 'Medium',
    },
  ];

  const optionItems: Record<string, unknown>[] = [];
  if (shown.has('workiq')) {
    optionItems.push(
      {
        type: 'Input.Toggle',
        id: 'enableWorkiq',
        title: 'Enable WorkIQ MCP (this 1:1 chat)',
        value: 'false',
        valueOn: 'true',
        valueOff: 'false',
      },
      {
        type: 'TextBlock',
        text: 'Grants access to your Microsoft 365 emails, calendar, Teams messages, and files in this 1:1 chat only.',
        size: 'Small',
        isSubtle: true,
        wrap: true,
        spacing: 'None',
      },
    );
  }

  if (shown.has('copilotConnectors')) {
    optionItems.push(
      {
        type: 'Input.Toggle',
        id: 'enableCopilotConnectors',
        title: 'Enable GitHub Copilot Connectors (this 1:1 chat)',
        value: 'false',
        valueOn: 'true',
        valueOff: 'false',
        ...(optionItems.length > 0 ? { spacing: 'Medium' } : {}),
      },
      {
        type: 'TextBlock',
        text: 'Uses your authenticated GitHub Copilot Connectors in this 1:1 chat only.',
        size: 'Small',
        isSubtle: true,
        wrap: true,
        spacing: 'None',
      },
    );
    if (!input.configDiscoveryEnabled) {
      optionItems.push({
        type: 'TextBlock',
        text: securityUrl
          ? `⚠️ Requires Local Config Discovery (bot-wide): Connectors stay inactive until you turn on Config Discovery in your local Console ([Security settings](${securityUrl})).`
          : '⚠️ Requires Local Config Discovery (bot-wide): Connectors stay inactive until you turn on Config Discovery in your local Console (Settings → Security).',
        size: 'Small',
        color: 'Attention',
        wrap: true,
        spacing: 'Small',
      });
    }
  }

  if (shown.has('autopilot')) {
    optionItems.push(
      {
        type: 'Input.Toggle',
        id: 'enableAutopilot',
        title: 'Enable Autopilot mode (this 1:1 chat · Recommended)',
        value: 'false',
        valueOn: 'true',
        valueOff: 'false',
        ...(optionItems.length > 0 ? { spacing: 'Medium' } : {}),
      },
      {
        type: 'TextBlock',
        text: 'Benefit: smoother multi-step execution with fewer interruptions and confirmation pauses. Risk: Twin executes multi-step tool and action sequences more autonomously without pausing for step-by-step confirmation. Applies strictly to this Owner 1:1 chat only (shared group chats & channels are unaffected, and existing guardrails still apply).',
        size: 'Small',
        isSubtle: true,
        wrap: true,
        spacing: 'None',
      },
    );
  }

  if (optionItems.length > 0) {
    body.push({
      type: 'Container',
      separator: true,
      spacing: 'Medium',
      items: [
        {
          type: 'TextBlock',
          text: 'THIS 1:1 CHAT',
          size: 'Small',
          weight: 'Bolder',
          isSubtle: true,
          wrap: true,
        },
        ...optionItems,
      ],
    });
  }

  if (input.sandboxActive) {
    body.push({
      type: 'TextBlock',
      text: securityUrl
        ? `OS Sandbox is active — WorkIQ and Copilot Connectors are locked off. Switch to Recommended in [Security settings](${securityUrl}) to enable them.`
        : 'OS Sandbox is active — WorkIQ and Copilot Connectors are locked off. Switch to Recommended in Console → Settings → Security to enable them.',
      size: 'Small',
      isSubtle: true,
      wrap: true,
      spacing: 'Small',
    });
  }

  body.push({
    type: 'TextBlock',
    text: convUrl && securityUrl
      ? `All toggles above apply to this 1:1 chat only. Manage per-chat settings ([This 1:1 chat](${convUrl})) or bot-wide Security Mode ([Security settings](${securityUrl})) in your local Console.`
      : 'All toggles above apply to this 1:1 chat only. Manage per-chat settings or bot-wide Security Mode in your local Console.',
    size: 'Small',
    isSubtle: true,
    wrap: true,
    separator: true,
    spacing: 'Medium',
  });

  const baseData = {
    action: OWNER_PERSONAL_SETUP_ACTION,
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
      title: 'Keep defaults',
      associatedInputs: 'none',
      data: { ...baseData, operation: 'keep_defaults' },
    },
  ];

  const openUrl = convUrl ?? securityUrl;
  if (openUrl) {
    actions.push({
      type: 'Action.OpenUrl',
      title: 'Open Console',
      url: openUrl,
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

export interface BuildOwnerPersonalSetupResolvedCardInput {
  scopeId: string;
  decision: 'applied' | 'ignored';
  appliedSummary: string[];
  connectorsNeedsConfigDiscovery?: boolean;
  workerReload?: OwnerPersonalSetupWorkerReload;
  consoleBaseUrl?: string;
  lang?: 'en' | 'zh-CN';
}

export function buildOwnerPersonalSetupResolvedCard(input: BuildOwnerPersonalSetupResolvedCardInput): Record<string, unknown> {
  const convUrl = consoleRouteUrl(input.consoleBaseUrl, `#/conversations/${encodeURIComponent(input.scopeId)}`);
  const securityUrl = consoleRouteUrl(input.consoleBaseUrl, '#/settings?section=security');
  const hasApplied = input.decision === 'applied' && input.appliedSummary.length > 0;
  const heading = hasApplied
    ? '✅ 1:1 chat settings updated'
    : '✅ Defaults kept for your 1:1 chat';
  const detail = hasApplied
    ? `Applied:\n${input.appliedSummary.map(item => `- ${item}`).join('\n')}`
    : input.appliedSummary.length > 0
      ? `No settings were enabled:\n${input.appliedSummary.map(item => `- ${item}`).join('\n')}`
      : 'No settings were changed. You can adjust settings for this 1:1 chat anytime in your local Console.';

  const body: Record<string, unknown>[] = [
    { type: 'TextBlock', text: heading, weight: 'Bolder', size: 'Medium', wrap: true },
    { type: 'TextBlock', text: detail, wrap: true, spacing: 'Small' },
  ];

  if (hasApplied && input.connectorsNeedsConfigDiscovery) {
    body.push({
      type: 'TextBlock',
      text: securityUrl
        ? `⚠️ Local Config Discovery is currently off (bot-wide). GitHub Copilot Connectors will stay inactive until you enable Config Discovery in your local Console ([Security settings](${securityUrl})).`
        : '⚠️ Local Config Discovery is currently off (bot-wide). GitHub Copilot Connectors will stay inactive until you enable Config Discovery in your local Console.',
      size: 'Small',
      color: 'Attention',
      wrap: true,
      spacing: 'Small',
    });
  }

  if (hasApplied) {
    const reloadNote = input.workerReload === 'reloaded'
      ? 'Your idle 1:1 session was refreshed so the new settings take effect on your next message.'
      : input.workerReload === 'deferred_busy'
        ? 'A turn is currently running in this 1:1 chat — your settings are saved and will take effect after the active turn finishes (no active turn was interrupted).'
        : 'Your new settings will take effect automatically on your next message.';
    body.push({
      type: 'TextBlock',
      text: reloadNote,
      size: 'Small',
      isSubtle: true,
      wrap: true,
      spacing: 'Small',
    });
  }

  const openUrl = input.connectorsNeedsConfigDiscovery ? (securityUrl ?? convUrl) : (convUrl ?? securityUrl);
  const actions: Record<string, unknown>[] = openUrl
    ? [{ type: 'Action.OpenUrl', title: 'Open Console', url: openUrl }]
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

export interface OwnerPersonalSetupActionInput {
  conversationId: string;
  conversationType?: string;
  tenantId?: string;
  personalIdentity?: PersonalChatIdentity;
  actorAadId?: string;
  actorMri?: string;
  botAppId?: string;
  replyToId?: string;
  value: unknown;
}

export type OwnerPersonalSetupActionResult =
  | {
      ok: true;
      decision: 'applied' | 'ignored';
      applied: string[];
      alreadyDecided?: boolean;
      workerReload?: OwnerPersonalSetupWorkerReload;
      connectorsNeedsConfigDiscovery?: boolean;
    }
  | {
      ok: false;
      code: string;
      message: string;
    };

export interface OwnerPersonalSetupPromptResult {
  status: 'sent' | 'skipped' | 'deferred' | 'failed';
  reason?: string;
  messageId?: string;
}

export interface OwnerPersonalSetupHost {
  readonly ownerAadId?: string;
  readonly botAppId?: string;
  readonly tenantId?: string;
  readonly defaultCopilotConnectorsEnabled?: boolean;
  readonly conversations: {
    get(id: string): ConversationRow | null | undefined;
    getEffective(id: string): ConversationRow | null | undefined;
    configScopeId(id: string): string;
    hasPersonalIdentity(identity: PersonalChatIdentity, id?: string): boolean;
    latestPersonalSession(identity: PersonalChatIdentity): ConversationRow | null | undefined;
    setConversationWorkiqEnabled(conversationId: string, enabled: boolean): string[];
    setCopilotConnectorsEnabled(conversationId: string, enabled: boolean | null): void;
    setAgentMode(conversationId: string, mode: ConversationAgentMode | null): void;
    setOwnerPersonalSetupState(id: string, state: OwnerPersonalSetupState, cardJson?: string | null): void;
    updateOwnerPersonalSetupCard(id: string, cardJson: string | null): void;
  };
  readonly relay?: {
    hasRelayCapability?: (capability: string) => boolean;
    waitForRelayCapabilities?: (requiredCaps: readonly string[], conversationId?: string) => Promise<boolean>;
    sendOwnerTargetedCard?: (req: {
      conversationId: string;
      card: Record<string, unknown>;
      notifyOwner?: boolean;
      requiredCapabilities?: readonly string[];
    }) => Promise<{ messageId?: string; error?: { code?: string; message?: string } }>;
    updateOwnerTargetedCard?: (req: {
      conversationId: string;
      messageId: string;
      card: Record<string, unknown>;
      notifyOwner?: boolean;
      requiredCapabilities?: readonly string[];
    }) => Promise<{ messageId?: string; error?: { code?: string; message?: string } }>;
  };
  isConfigDiscoveryEnabled: () => boolean;
  isSandboxActive?: (scopeId: string) => boolean;
  getDefaultAgentMode?: () => string | undefined;
  resolveConsoleBaseUrl: () => string | undefined;
  reloadIdlePersonalWorker: (
    scopeId: string,
    deliveryConversationId: string,
    opts?: { preserveMode?: boolean },
  ) => Promise<Exclude<OwnerPersonalSetupWorkerReload, 'not_needed'>>;
  nowMs?: () => number;
}

function sameId(a: string | undefined, b: string | undefined): boolean {
  return !!a && !!b && a.toLowerCase() === b.toLowerCase();
}

export class OwnerPersonalSetupCoordinator {
  private readonly scopeLocks = new Map<string, Promise<unknown>>();

  constructor(private readonly host: OwnerPersonalSetupHost) {}

  private withScopeLock<T>(scopeId: string, fn: () => Promise<T>): Promise<T> {
    const previous = this.scopeLocks.get(scopeId) ?? Promise.resolve();
    const result = previous.then(fn, fn);
    const tracked = result.then(() => undefined, () => undefined).finally(() => {
      if (this.scopeLocks.get(scopeId) === tracked) {
        this.scopeLocks.delete(scopeId);
      }
    });
    this.scopeLocks.set(scopeId, tracked);
    return result;
  }

  async waitForScopeIdle(scopeId: string): Promise<void> {
    const pending = this.scopeLocks.get(scopeId);
    if (pending) await pending;
  }

  private resolveOwnerIdentity(tenantId: string | null | undefined): PersonalChatIdentity | null {
    const ownerAadId = this.host.ownerAadId?.trim();
    const botAppId = this.host.botAppId?.trim();
    const effectiveTenantId = (tenantId ?? this.host.tenantId)?.trim();
    if (
      !ownerAadId || !botAppId || !effectiveTenantId
      || !AAD_OBJECT_ID_PATTERN.test(ownerAadId)
      || !AAD_OBJECT_ID_PATTERN.test(botAppId)
      || !AAD_OBJECT_ID_PATTERN.test(effectiveTenantId)
    ) {
      return null;
    }
    return { tenantId: effectiveTenantId, botAppId, userId: ownerAadId };
  }

  private isConnectorsEffectivelyEnabled(conv: ConversationRow): boolean {
    const defaultOn = this.host.defaultCopilotConnectorsEnabled === true;
    return conv.copilotConnectorsEnabled === true
      || (conv.copilotConnectorsEnabled == null && defaultOn);
  }

  async maybePrompt(
    conversationId: string,
    trigger: OwnerPersonalSetupTrigger,
  ): Promise<OwnerPersonalSetupPromptResult> {
    if (!conversationId || conversationId.startsWith('test.') || isPersonalTaskConversationId(conversationId)) {
      return { status: 'skipped', reason: 'not-eligible-chat' };
    }
    const initialConv = this.host.conversations.getEffective(conversationId);
    if (!initialConv || initialConv.kind !== 'personal') {
      return { status: 'skipped', reason: 'not-personal' };
    }
    if (initialConv.enabled === 0) {
      return { status: 'skipped', reason: 'conversation-disabled' };
    }
    if (initialConv.ownerPersonalSetupState !== 'pending') {
      return { status: 'skipped', reason: 'already-decided' };
    }

    const ownerIdentity = this.resolveOwnerIdentity(initialConv.tenantId);
    if (!ownerIdentity) {
      return { status: 'deferred', reason: 'identity-unavailable' };
    }

    let deliveryId: string | undefined;
    if (isPersonalChatScopeId(initialConv.id)) {
      const latest = this.host.conversations.latestPersonalSession(ownerIdentity);
      if (latest && this.host.conversations.configScopeId(latest.id) === initialConv.id) {
        deliveryId = latest.chatParentId ?? latest.id;
      }
    } else {
      deliveryId = initialConv.chatParentId ?? initialConv.id;
    }
    if (!deliveryId || !this.host.conversations.hasPersonalIdentity(ownerIdentity, deliveryId)) {
      return { status: 'skipped', reason: 'not-verified-owner-personal' };
    }

    const scopeId = this.host.conversations.configScopeId(deliveryId);
    return this.withScopeLock(scopeId, async () => {
      const latestConv = this.host.conversations.getEffective(scopeId)
        ?? this.host.conversations.getEffective(deliveryId);
      if (!latestConv || latestConv.kind !== 'personal' || latestConv.enabled === 0) {
        return { status: 'skipped', reason: 'state-changed' };
      }
      if (latestConv.ownerPersonalSetupState !== 'pending') {
        return { status: 'skipped', reason: 'already-decided' };
      }
      if (!this.host.conversations.hasPersonalIdentity(ownerIdentity, deliveryId)) {
        return { status: 'skipped', reason: 'not-verified-owner-personal' };
      }

      const cardState = parseOwnerPersonalSetupCardState(latestConv.ownerPersonalSetupCardJson);
      if (cardState.cards.length > 0) {
        return { status: 'skipped', reason: 'already-sent' };
      }

      const effectiveAgentMode = latestConv.agentMode ?? this.host.getDefaultAgentMode?.();
      const sandboxActive = this.host.isSandboxActive?.(scopeId) === true;
      const shownOptions = listEligibleOwnerPersonalSetupOptions({
        workiqEnabled: (latestConv.enabledBuiltinMcp ?? []).includes('workiq'),
        copilotConnectorsEnabled: this.isConnectorsEffectivelyEnabled(latestConv),
        effectiveAgentMode,
        sandboxActive,
      });
      if (shownOptions.length === 0) {
        this.host.conversations.setOwnerPersonalSetupState(scopeId, 'not_required');
        return { status: 'skipped', reason: 'all-options-enabled' };
      }

      const relay = this.host.relay;
      const requiredCapabilities = [OWNER_TARGETED_CARDS_RELAY_CAP, OWNER_PERSONAL_SETUP_RELAY_CAP];
      if (typeof relay?.waitForRelayCapabilities === 'function') {
        await relay.waitForRelayCapabilities(requiredCapabilities, deliveryId);
      }
      const hasTargetedCap = !!relay?.sendOwnerTargetedCard
        && (typeof relay.hasRelayCapability !== 'function'
          || requiredCapabilities.every(cap => relay.hasRelayCapability!(cap)));
      if (!hasTargetedCap) {
        log.info('targeted cards unavailable; deferring owner 1:1 setup card', { scopeId, deliveryId, trigger });
        return { status: 'deferred', reason: 'relay-unavailable' };
      }

      const card = buildOwnerPersonalSetupCard({
        scopeId,
        deliveryConversationId: deliveryId,
        botAppId: ownerIdentity.botAppId,
        shownOptions,
        configDiscoveryEnabled: this.host.isConfigDiscoveryEnabled(),
        sandboxActive,
        agentMode: effectiveAgentMode,
        consoleBaseUrl: this.host.resolveConsoleBaseUrl(),
        lang: 'en',
      });

      try {
        const res = await relay.sendOwnerTargetedCard!({
          conversationId: deliveryId,
          card,
          notifyOwner: false,
          requiredCapabilities,
        });
        if (res.messageId && !res.error) {
          cardState.cards.push({
            deliveryConversationId: deliveryId,
            cardMessageId: res.messageId,
            shownOptions,
            lang: 'en',
          });
          this.host.conversations.updateOwnerPersonalSetupCard(
            scopeId,
            serializeOwnerPersonalSetupCardState(cardState),
          );
          log.info('owner 1:1 setup card delivered', {
            scopeId, deliveryId, trigger, messageId: res.messageId, shownOptions,
          });
          return { status: 'sent', messageId: res.messageId };
        }
        const code = res.error?.code ?? 'DELIVERY_UNCERTAIN';
        log.warn('owner 1:1 setup card delivery unconfirmed', { scopeId, deliveryId, trigger, code });
        return { status: code === 'NO_THREAD_REF' ? 'deferred' : 'failed', reason: code };
      } catch (err) {
        log.warn('owner 1:1 setup card delivery threw', {
          scopeId, deliveryId, trigger, err: err instanceof Error ? err.message : String(err),
        });
        return { status: 'failed', reason: 'SEND_THREW' };
      }
    });
  }

  async handleAction(input: OwnerPersonalSetupActionInput): Promise<OwnerPersonalSetupActionResult> {
    const parsed = parseOwnerPersonalSetupCardAction(input.value);
    if (!parsed) {
      log.info('card action rejected', { conversationId: input.conversationId, reason: 'invalid-payload' });
      return { ok: false, code: 'INVALID_PAYLOAD', message: 'Invalid owner 1:1 setup card payload.' };
    }

    const ownerAadId = this.host.ownerAadId?.trim();
    const expectedBotAppId = this.host.botAppId?.trim();
    const expectedTenantId = this.host.tenantId?.trim();
    const replyToId = input.replyToId?.trim();

    if (
      !ownerAadId || !sameId(input.actorAadId, ownerAadId)
      || !input.actorMri || !/^(?:29:|8:orgid:)/i.test(input.actorMri)
      || !expectedBotAppId || !sameId(input.botAppId, expectedBotAppId) || !sameId(parsed.botAppId, expectedBotAppId)
      || !input.tenantId || (expectedTenantId && !sameId(input.tenantId, expectedTenantId))
      || !replyToId
      || input.conversationType !== 'personal'
      || !input.personalIdentity
      || !sameId(input.personalIdentity.userId, ownerAadId)
      || !sameId(input.personalIdentity.botAppId, expectedBotAppId)
      || !sameId(input.personalIdentity.tenantId, input.tenantId)
    ) {
      log.warn('card action rejected (unauthorized)', {
        conversationId: input.conversationId,
        hasReplyToId: !!replyToId,
        conversationType: input.conversationType,
      });
      return { ok: false, code: 'UNAUTHORIZED', message: 'Only the bot owner in their 1:1 personal chat can submit this setup card.' };
    }

    const conv = this.host.conversations.getEffective(input.conversationId);
    if (!conv || conv.kind !== 'personal' || isPersonalTaskConversationId(conv.id) || conv.id.startsWith('test.')) {
      return { ok: false, code: 'INVALID_SCOPE', message: 'Setup card applies only to the owner 1:1 personal chat.' };
    }

    const ownerIdentity: PersonalChatIdentity = {
      tenantId: expectedTenantId ?? input.tenantId,
      botAppId: expectedBotAppId,
      userId: ownerAadId,
    };
    const deliveryTargetId = conv.chatParentId ?? conv.id;
    if (!this.host.conversations.hasPersonalIdentity(ownerIdentity, deliveryTargetId)) {
      log.warn('card action rejected (unverified personal identity)', { conversationId: input.conversationId });
      return { ok: false, code: 'UNAUTHORIZED', message: 'Personal chat identity could not be verified for the bot owner.' };
    }

    const actualScopeId = this.host.conversations.configScopeId(conv.id);
    if (actualScopeId !== parsed.scopeId) {
      log.warn('card action rejected (scope mismatch)', {
        conversationId: input.conversationId, actualScopeId, payloadScopeId: parsed.scopeId,
      });
      return { ok: false, code: 'SCOPE_MISMATCH', message: 'Card scope does not match this 1:1 conversation.' };
    }

    return this.withScopeLock(actualScopeId, async () => {
      const latestConv = this.host.conversations.getEffective(actualScopeId) ?? conv;
      const cardState = parseOwnerPersonalSetupCardState(latestConv.ownerPersonalSetupCardJson);
      const matchedCard = cardState.cards.find(entry =>
        entry.cardMessageId === replyToId
        && entry.deliveryConversationId === parsed.conversationId
        && (entry.deliveryConversationId === deliveryTargetId
          || entry.deliveryConversationId === input.conversationId
          || this.host.conversations.hasPersonalIdentity(ownerIdentity, entry.deliveryConversationId)));

      if (!matchedCard) {
        log.warn('card action rejected (unmatched card message)', {
          scopeId: actualScopeId, conversationId: input.conversationId, replyToId,
        });
        return { ok: false, code: 'STALE_CARD', message: 'This setup card is not active for this conversation.' };
      }

      const updateCardsInPlace = async (
        card: Record<string, unknown>,
        targets = cardState.cards,
      ): Promise<void> => {
        if (!this.host.relay?.updateOwnerTargetedCard) return;
        for (const entry of targets) {
          try {
            const res = await this.host.relay.updateOwnerTargetedCard({
              conversationId: entry.deliveryConversationId,
              messageId: entry.cardMessageId,
              card,
              notifyOwner: false,
            });
            if (res?.error || !res?.messageId) {
              log.warn('in-place card update unconfirmed', {
                scopeId: actualScopeId,
                messageId: entry.cardMessageId,
                code: res?.error?.code ?? 'UPDATE_UNCONFIRMED',
              });
            }
          } catch (err) {
            log.warn('in-place card update failed', {
              scopeId: actualScopeId,
              messageId: entry.cardMessageId,
              err: err instanceof Error ? err.message : String(err),
            });
          }
        }
      };

      if (latestConv.ownerPersonalSetupState !== 'pending') {
        const decision = cardState.decision ?? (latestConv.ownerPersonalSetupState === 'applied' ? 'applied' : 'ignored');
        const resolvedCard = buildOwnerPersonalSetupResolvedCard({
          scopeId: actualScopeId,
          decision,
          appliedSummary: cardState.appliedSummary ?? [],
          connectorsNeedsConfigDiscovery: cardState.connectorsNeedsConfigDiscovery,
          workerReload: cardState.workerReload,
          consoleBaseUrl: this.host.resolveConsoleBaseUrl(),
          lang: matchedCard.lang,
        });
        await updateCardsInPlace(resolvedCard, [matchedCard]);
        return {
          ok: true,
          decision,
          applied: cardState.appliedSummary ?? [],
          alreadyDecided: true,
          workerReload: cardState.workerReload,
          connectorsNeedsConfigDiscovery: cardState.connectorsNeedsConfigDiscovery,
        };
      }

      const nowMs = this.host.nowMs?.() ?? Date.now();

      if (parsed.operation === 'keep_defaults') {
        const nextState: OwnerPersonalSetupCardState = {
          ...cardState,
          decidedAt: nowMs,
          decision: 'ignored',
          appliedSummary: [],
          workerReload: 'not_needed',
        };
        this.host.conversations.setOwnerPersonalSetupState(
          actualScopeId,
          'ignored',
          serializeOwnerPersonalSetupCardState(nextState),
        );
        const resolvedCard = buildOwnerPersonalSetupResolvedCard({
          scopeId: actualScopeId,
          decision: 'ignored',
          appliedSummary: [],
          consoleBaseUrl: this.host.resolveConsoleBaseUrl(),
          lang: matchedCard.lang,
        });
        await updateCardsInPlace(resolvedCard);
        log.info('owner kept 1:1 defaults', { scopeId: actualScopeId });
        return { ok: true, decision: 'ignored', applied: [], workerReload: 'not_needed' };
      }

      // operation === 'apply': mutate ONLY explicitly checked 1:1-scoped options that were shown on this card.
      const shown = new Set<OwnerPersonalSetupOptionKey>(matchedCard.shownOptions);
      const applied: string[] = [];
      const blockedBySandbox: string[] = [];
      const sandboxActive = this.host.isSandboxActive?.(actualScopeId) === true;
      let connectorsApplied = false;
      let agentModeApplied = false;

      if (shown.has('workiq') && isToggleChecked(parsed.enableWorkiq)) {
        if (sandboxActive) {
          blockedBySandbox.push('WorkIQ MCP: not enabled (locked off while OS Sandbox is active)');
        } else {
          this.host.conversations.setConversationWorkiqEnabled(actualScopeId, true);
          applied.push('WorkIQ MCP: enabled for this 1:1 chat');
        }
      }
      if (shown.has('copilotConnectors') && isToggleChecked(parsed.enableCopilotConnectors)) {
        if (sandboxActive) {
          blockedBySandbox.push('GitHub Copilot Connectors: not enabled (locked off while OS Sandbox is active)');
        } else {
          this.host.conversations.setCopilotConnectorsEnabled(actualScopeId, true);
          applied.push('GitHub Copilot Connectors: enabled for this 1:1 chat');
          connectorsApplied = true;
        }
      }
      if (shown.has('autopilot') && isToggleChecked(parsed.enableAutopilot)) {
        this.host.conversations.setAgentMode(actualScopeId, 'autopilot');
        applied.push('Autopilot mode: enabled for this 1:1 chat');
        agentModeApplied = true;
      }

      if (applied.length === 0) {
        const nextState: OwnerPersonalSetupCardState = {
          ...cardState,
          decidedAt: nowMs,
          decision: 'ignored',
          appliedSummary: blockedBySandbox,
          workerReload: 'not_needed',
        };
        this.host.conversations.setOwnerPersonalSetupState(
          actualScopeId,
          'ignored',
          serializeOwnerPersonalSetupCardState(nextState),
        );
        const resolvedCard = buildOwnerPersonalSetupResolvedCard({
          scopeId: actualScopeId,
          decision: 'ignored',
          appliedSummary: blockedBySandbox,
          consoleBaseUrl: this.host.resolveConsoleBaseUrl(),
          lang: matchedCard.lang,
        });
        await updateCardsInPlace(resolvedCard);
        log.info('owner submitted 1:1 setup card with no options applied', { scopeId: actualScopeId, blockedBySandbox });
        return { ok: true, decision: 'ignored', applied: blockedBySandbox, workerReload: 'not_needed' };
      }
      applied.push(...blockedBySandbox);

      const connectorsNeedsConfigDiscovery = connectorsApplied && !this.host.isConfigDiscoveryEnabled();
      let workerReload: OwnerPersonalSetupWorkerReload = 'not_loaded';
      try {
        workerReload = await this.host.reloadIdlePersonalWorker(
          actualScopeId,
          matchedCard.deliveryConversationId,
          { preserveMode: !agentModeApplied },
        );
      } catch (err) {
        log.warn('idle personal worker reload failed after applying 1:1 setup', {
          scopeId: actualScopeId,
          err: err instanceof Error ? err.message : String(err),
        });
        workerReload = 'deferred_busy';
      }

      const nextState: OwnerPersonalSetupCardState = {
        ...cardState,
        decidedAt: nowMs,
        decision: 'applied',
        appliedSummary: applied,
        connectorsNeedsConfigDiscovery,
        workerReload,
      };
      this.host.conversations.setOwnerPersonalSetupState(
        actualScopeId,
        'applied',
        serializeOwnerPersonalSetupCardState(nextState),
      );

      const resolvedCard = buildOwnerPersonalSetupResolvedCard({
        scopeId: actualScopeId,
        decision: 'applied',
        appliedSummary: applied,
        connectorsNeedsConfigDiscovery,
        workerReload,
        consoleBaseUrl: this.host.resolveConsoleBaseUrl(),
        lang: matchedCard.lang,
      });
      await updateCardsInPlace(resolvedCard);
      log.info('owner applied 1:1 setup selections', {
        scopeId: actualScopeId,
        appliedCount: applied.length,
        workerReload,
        connectorsNeedsConfigDiscovery,
      });
      return {
        ok: true,
        decision: 'applied',
        applied,
        workerReload,
        connectorsNeedsConfigDiscovery,
      };
    });
  }
}
