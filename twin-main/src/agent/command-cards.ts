import { z } from 'zod';
import type { CommandQuickAction, TeamsCommandReply } from '../../../protocol/relay.js';
import type { ModelState } from './model-command.js';

export const COMMAND_CARD_ACTION = 'commandCard';
export const COMMAND_CARDS_RELAY_CAP = 'teams-command-cards-v1';

const MAX_CARD_BYTES = 23_000;
const ACTIONS_PER_ROW = 5;
const CHIP_ROW_MAX_UNITS = 64;
const CHIPS_PER_ROW = 5;

/**
 * Commands whose successful output is safe and useful to share into a shared
 * channel thread or group chat. Sensitive commands (`/env`, `/login`,
 * `/setting`) and pure action receipts are intentionally excluded.
 */
export const SHAREABLE_COMMANDS = new Set([
  'btw', 'ask', 'todos', 'session', 'model', 'context', 'usage', 'status',
  'skills', 'mcp', 'help',
]);

export function isCommandShareable(
  name: string,
  input: string,
  reply: Pick<TeamsCommandReply, 'ok' | 'confirmationRequired'>,
): boolean {
  if (!reply.ok || reply.confirmationRequired) return false;
  if (!SHAREABLE_COMMANDS.has(name)) return false;
  const trimmed = input.trim().toLowerCase();
  if (name === 'model') {
    return trimmed === '';
  }
  return true;
}

export interface BuildModelQuickActionsOptions {
  canApplyGlobal?: boolean;
  isGlobalDefault?: boolean;
}

export function buildModelQuickActions(
  state: Pick<
    ModelState,
    'currentModelId' | 'models' | 'supportedEfforts' | 'supportedTiers' | 'effort' | 'tier'
  >,
  options?: BuildModelQuickActionsOptions,
): CommandQuickAction[] {
  const actions: CommandQuickAction[] = [];
  for (const id of state.models) {
    const current = id === state.currentModelId;
    actions.push({
      label: current ? `✓ ${id}` : id,
      ...(current ? { disabled: true, style: 'positive' as const } : { command: `/model ${id}` }),
      group: 'Models',
    });
  }
  for (const effort of state.supportedEfforts) {
    const current = effort === state.effort;
    actions.push({
      label: current ? `✓ ${effort}` : effort,
      ...(current ? { disabled: true, style: 'positive' as const } : { command: `/model effort=${effort}` }),
      group: 'Effort',
    });
  }
  if (state.supportedTiers.length > 1) {
    for (const tier of state.supportedTiers) {
      const current = tier === state.tier;
      actions.push({
        label: current ? `✓ ${tier}` : tier,
        ...(current ? { disabled: true, style: 'positive' as const } : { command: `/model tier=${tier}` }),
        group: 'Context tier',
      });
    }
  }
  if (options?.canApplyGlobal && state.currentModelId) {
    if (options.isGlobalDefault) {
      actions.push({
        label: '✓ Global default',
        group: 'Global',
        disabled: true,
        style: 'positive',
      });
    } else {
      actions.push({
        label: 'Apply to global default',
        command: '/model scope=global',
        group: 'Global',
      });
    }
  }
  return actions;
}

export function buildConfirmationQuickActions(confirmCommand: string, confirmLabel: string): CommandQuickAction[] {
  return [
    { label: confirmLabel, command: confirmCommand, style: 'destructive', group: 'Confirm' },
    { label: 'Cancel', cancel: true, group: 'Confirm' },
  ];
}

export function buildSessionQuickActions(input: string, outputText: string): CommandQuickAction[] {
  const norm = input.trim().toLowerCase();
  const views: Array<{ key: string; label: string; command: string }> = [
    { key: 'info', label: 'Info', command: '/session info' },
    { key: 'files', label: 'Files', command: '/session files' },
    { key: 'plan', label: 'Plan', command: '/session plan' },
    { key: 'checkpoints', label: 'Checkpoints', command: '/session checkpoints' },
  ];
  const actions: CommandQuickAction[] = views.map(view => {
    const active = norm === view.key;
    return {
      label: active ? `✓ ${view.label}` : view.label,
      ...(active ? { disabled: true, style: 'positive' as const } : { command: view.command }),
      group: 'Session views',
    };
  });
  if (norm === 'checkpoints') {
    const seen = new Set<string>();
    for (const match of outputText.matchAll(/^\s*(?:[-*•]\s*)?(?:checkpoint\s*)?#?([1-9]\d{0,2})(?:[.:)\s—-]|$)/gim)) {
      const n = match[1]!;
      if (seen.has(n)) continue;
      seen.add(n);
      actions.push({
        label: `#${n}`,
        command: `/session checkpoints ${n}`,
        group: 'Inspect checkpoint',
      });
      if (seen.size >= 15) break;
    }
  }
  return actions;
}

export function buildStatusQuickActions(state: { idle: boolean; hasSession: boolean }): CommandQuickAction[] {
  if (!state.idle) {
    return [
      { label: 'Stop (/stop)', command: '/stop', style: 'destructive', group: 'Actions' },
      { label: 'Refresh', command: '/status', group: 'Actions' },
    ];
  }
  if (state.hasSession) {
    return [
      { label: 'Refresh', command: '/status', group: 'Actions' },
      { label: '/context', command: '/context', group: 'Inspect' },
      { label: '/todos', command: '/todos', group: 'Inspect' },
      { label: '/model', command: '/model', group: 'Inspect' },
      { label: 'Restart worker', command: '/restart', group: 'Actions' },
    ];
  }
  return [
    { label: 'Refresh', command: '/status', group: 'Actions' },
    { label: '/model', command: '/model', group: 'Inspect' },
  ];
}

export function buildContextQuickActions(): CommandQuickAction[] {
  return [
    { label: 'Compact (/compact)', command: '/compact', group: 'Actions' },
    { label: 'Model (/model)', command: '/model', group: 'Actions' },
    { label: 'Reset context (/new-session)', command: '/new-session', style: 'destructive', group: 'Actions' },
  ];
}

export function buildStopQuickActions(replyText: string): CommandQuickAction[] {
  const actions: CommandQuickAction[] = [
    { label: 'Check status (/status)', command: '/status', group: 'Actions' },
    { label: 'Restart worker (/restart)', command: '/restart', group: 'Actions' },
  ];
  if (replyText.includes('/restart-copilot')) {
    actions.push({
      label: 'Restart Copilot (/restart-copilot)',
      command: '/restart-copilot',
      style: 'destructive',
      group: 'Actions',
    });
  }
  return actions;
}

const IGNORED_SKILL_TOKENS = new Set([
  'skills', 'available', 'project', 'user', 'builtin', 'built-in', 'plugin', 'sdk',
  'custom', 'none', 'no', 'name', 'description', 'location', 'source', 'total', 'loaded',
]);

export function parseSkillNamesFromOutput(outputText: string): string[] {
  const names: string[] = [];
  const seen = new Set<string>();
  for (const rawLine of outputText.split(/\r?\n/)) {
    const line = rawLine.trim();
    if (!line || /^#+\s/.test(line) || /^[-=|+]+$/.test(line)) continue;
    // Match bullets like `- twin-devloop — ...`, `• **ponytail**: ...`, `| `twin-test` | ...`, or `  skill-name  description`
    const match = /^(?:[-*•]\s+|\|\s*)?(?:\*\*|`)?([a-zA-Z0-9][a-zA-Z0-9._-]{0,63})(?:\*\*|`)?(?:\s*(?:[-—:|(]|\s{2,})|$)/.exec(line);
    if (!match) continue;
    const candidate = match[1]!;
    const lower = candidate.toLowerCase();
    if (IGNORED_SKILL_TOKENS.has(lower) || seen.has(lower)) continue;
    // Avoid matching ordinary prose sentences unless line is bullet/code/table formatted
    const structured = /^(?:[-*•]\s|\|\s|`|\*\*)/.test(line) || /\s{2,}/.test(line) || /\s[-—:]\s/.test(line);
    if (!structured) continue;
    seen.add(lower);
    names.push(candidate);
  }
  return names;
}

export function buildSkillsQuickActions(input: string, outputText: string): CommandQuickAction[] {
  const trimmed = input.trim().toLowerCase();
  if (trimmed.startsWith('info ')) {
    return [{ label: 'All skills (/skills list)', command: '/skills list', group: 'Skills' }];
  }
  const names = parseSkillNamesFromOutput(outputText);
  return names.map(name => ({
    label: name,
    command: `/skills info ${name}`,
    group: 'Skill details',
  }));
}

export function buildModeQuickActions(currentMode: 'interactive' | 'autopilot' | 'plan'): CommandQuickAction[] {
  if (currentMode === 'plan') {
    return [{ label: 'Exit Plan (/plan)', command: '/plan', style: 'positive', group: 'Mode' }];
  }
  if (currentMode === 'autopilot') {
    return [
      { label: 'Interactive (/autopilot)', command: '/autopilot', group: 'Mode' },
      { label: 'Plan (/plan)', command: '/plan', group: 'Mode' },
    ];
  }
  return [
    { label: 'Autopilot (/autopilot)', command: '/autopilot', style: 'positive', group: 'Mode' },
    { label: 'Plan (/plan)', command: '/plan', group: 'Mode' },
  ];
}

export function buildToggleQuickActions(wantEnabled: boolean, targetArg: string): CommandQuickAction[] {
  const suffix = targetArg.trim() ? ` ${targetArg.trim()}` : '';
  return wantEnabled
    ? [{ label: 'Disable', command: `/disable${suffix}`, group: 'Actions' }]
    : [{ label: 'Enable', command: `/enable${suffix}`, style: 'positive', group: 'Actions' }];
}

export function buildAmbiguousToggleQuickActions(
  commandName: 'enable' | 'disable',
  candidates: Array<{ id: string; label: string }>,
): CommandQuickAction[] {
  return candidates.map(row => ({
    label: row.label.slice(0, 48),
    command: `/${commandName} ${row.id}`,
    group: `Select conversation to ${commandName}`,
  }));
}

export function buildHelpQuickActions(): CommandQuickAction[] {
  return [
    '/status', '/model', '/context', '/usage', '/todos', '/session', '/skills list', '/mcp list', '/setting list',
  ].map(command => ({ label: command, command, group: 'Quick run' }));
}

export function buildSettingListQuickActions(): CommandQuickAction[] {
  return [
    'suggested-actions', 'message-processing', 'main-agent-tracker', 'copilot-subagent-tracker',
    'agent-mode', 'local-history', 'working-hours',
  ].map(setting => ({ label: setting, command: `/setting get ${setting}`, group: 'Inspect setting' }));
}

function extractCurrentSettingScalar(state: unknown): string | null {
  if (state === null) return 'null';
  if (typeof state === 'boolean' || typeof state === 'string') return String(state);
  if (state && typeof state === 'object') {
    const record = state as Record<string, unknown>;
    const candidate = 'effective' in record ? record.effective
      : 'stored' in record ? record.stored
      : record;
    if (candidate === null) return 'null';
    if (typeof candidate === 'boolean' || typeof candidate === 'string') return String(candidate);
    if (candidate && typeof candidate === 'object') {
      const inner = candidate as Record<string, unknown>;
      if (typeof inner.mode === 'string') return inner.mode;
      if (inner.mode === null) return 'null';
      if (typeof inner.enabled === 'boolean') return String(inner.enabled);
      if (inner.enabled === null) return 'null';
    }
  }
  return null;
}

export function buildSettingGetQuickActions(
  setting: string,
  valueSyntax: string,
  currentState: unknown,
  scopeId?: string,
): CommandQuickAction[] {
  const firstSegment = valueSyntax.split(/\s+or\s+/i)[0]?.trim() ?? '';
  if (!firstSegment || firstSegment.startsWith('{') || firstSegment.startsWith('[') || firstSegment.includes(',')) {
    return [];
  }
  const options = firstSegment.split('|').map(part => part.trim()).filter(Boolean);
  if (options.length < 2 || !options.every(opt => /^(?:true|false|null|[a-z][a-z-]*)$/.test(opt))) {
    return [];
  }
  const current = extractCurrentSettingScalar(currentState);
  const scopeSuffix = scopeId ? ` --scope ${scopeId}` : '';
  return options.map(opt => {
    const active = current === opt;
    return {
      label: active ? `✓ ${opt}` : opt,
      ...(active
        ? { disabled: true, style: 'positive' as const }
        : { command: `/setting set ${setting} ${opt}${scopeSuffix}` }),
      group: `Set ${setting}`,
    };
  });
}

// ---- Adaptive Card builder ----

function chunkArray<T>(items: readonly T[], size: number): T[][] {
  const chunks: T[][] = [];
  for (let i = 0; i < items.length; i += size) chunks.push(items.slice(i, i + size));
  return chunks;
}

function buildSubmitAction(item: CommandQuickAction, commandId: string): Record<string, unknown> {
  const styleProp = item.style && item.style !== 'default' ? { style: item.style } : {};
  if (item.url) {
    return { type: 'Action.OpenUrl', title: item.label, url: item.url, ...styleProp };
  }
  if (item.disabled) {
    return {
      type: 'Action.Submit',
      title: item.label,
      isEnabled: false,
      associatedInputs: 'none',
      ...styleProp,
      data: { action: COMMAND_CARD_ACTION, op: 'noop' },
    };
  }
  if (item.cancel) {
    return {
      type: 'Action.Submit',
      title: item.label,
      associatedInputs: 'none',
      ...styleProp,
      data: { action: COMMAND_CARD_ACTION, op: 'cancel', sourceCommandId: commandId },
    };
  }
  return {
    type: 'Action.Submit',
    title: item.label,
    associatedInputs: 'none',
    ...styleProp,
    data: {
      action: COMMAND_CARD_ACTION,
      op: 'run',
      command: item.command ?? '',
      sourceCommandId: commandId,
    },
  };
}

/** Pack chips by estimated display width so long labels never truncate in Teams ColumnSet. */
function packChipRows(items: readonly CommandQuickAction[]): CommandQuickAction[][] {
  const rows: CommandQuickAction[][] = [];
  let row: CommandQuickAction[] = [];
  let units = 0;
  for (const item of items) {
    const widthUnits = item.label.length + 4;
    if (row.length > 0 && (units + widthUnits > CHIP_ROW_MAX_UNITS || row.length >= CHIPS_PER_ROW)) {
      rows.push(row);
      row = [];
      units = 0;
    }
    row.push(item);
    units += widthUnits;
  }
  if (row.length) rows.push(row);
  return rows;
}

function buildChipRowBlock(items: readonly CommandQuickAction[], commandId: string): Record<string, unknown> {
  return {
    type: 'ColumnSet',
    spacing: 'Small',
    columns: [
      ...items.map(item => {
        const active = !!item.disabled;
        const destructive = item.style === 'destructive';
        const selectAction = active
          ? undefined
          : item.url
            ? { type: 'Action.OpenUrl', title: item.label, url: item.url }
            : item.cancel
              ? {
                type: 'Action.Submit',
                title: item.label,
                associatedInputs: 'none',
                data: { action: COMMAND_CARD_ACTION, op: 'cancel', sourceCommandId: commandId },
              }
              : {
                type: 'Action.Submit',
                title: item.label,
                associatedInputs: 'none',
                data: {
                  action: COMMAND_CARD_ACTION,
                  op: 'run',
                  command: item.command ?? '',
                  sourceCommandId: commandId,
                },
              };
        return {
          type: 'Column',
          width: 'auto',
          items: [{
            type: 'Container',
            style: active ? 'accent' : destructive ? 'attention' : 'emphasis',
            spacing: 'None',
            ...(selectAction ? { selectAction } : {}),
            items: [{
              type: 'TextBlock',
              text: item.label,
              weight: active ? 'Bolder' : 'Default',
              color: active ? 'Accent' : destructive ? 'Attention' : 'Default',
              spacing: 'None',
              wrap: false,
            }],
          }],
        };
      }),
      { type: 'Column', width: 'stretch', items: [] },
    ],
  };
}

function buildQuickActionBlocks(
  actions: readonly CommandQuickAction[],
  commandId: string,
): { bodyBlocks: Record<string, unknown>[]; footerActions: Record<string, unknown>[] } {
  if (!actions.length) return { bodyBlocks: [], footerActions: [] };
  const groups = new Map<string, CommandQuickAction[]>();
  const footerActions: Record<string, unknown>[] = [];
  for (const action of actions) {
    if (action.group === 'Global') {
      footerActions.push(buildSubmitAction(action, commandId));
      continue;
    }
    const key = action.group ?? '';
    const list = groups.get(key);
    if (list) list.push(action);
    else groups.set(key, [action]);
  }
  const bodyBlocks: Record<string, unknown>[] = [];
  const showGroupLabels = groups.size > 1 || (groups.size === 1 && ![...groups.keys()][0]!.match(/^(?:Confirm|)$/));
  for (const [groupName, items] of groups) {
    const useStandardButtons = groupName === 'Confirm' || items.some(item => item.cancel || !!item.url);
    if (showGroupLabels && groupName && !useStandardButtons) {
      bodyBlocks.push({
        type: 'TextBlock',
        text: `**${groupName}**`,
        isSubtle: true,
        wrap: true,
        spacing: 'Small',
      });
    }
    if (useStandardButtons) {
      for (const row of chunkArray(items, ACTIONS_PER_ROW)) {
        bodyBlocks.push({
          type: 'ActionSet',
          spacing: 'Small',
          actions: row.map(item => buildSubmitAction(item, commandId)),
        });
      }
    } else {
      for (const row of packChipRows(items)) {
        bodyBlocks.push(buildChipRowBlock(row, commandId));
      }
    }
  }
  return { bodyBlocks, footerActions };
}

function buildFooterBlocks(
  commandName: string,
  commandId: string,
  showShare: boolean,
  shared: { messageId?: string; at: number } | undefined,
  extraFooterActions: readonly Record<string, unknown>[],
): Record<string, unknown>[] {
  const blocks: Record<string, unknown>[] = [];
  const actions: Record<string, unknown>[] = [];
  if (showShare && !shared) {
    const isBtw = commandName === 'btw' || commandName === 'ask';
    if (isBtw) {
      actions.push(
        {
          type: 'Action.Submit',
          title: 'Share answer to conversation',
          style: 'positive',
          associatedInputs: 'none',
          data: { action: COMMAND_CARD_ACTION, op: 'share', commandId, mode: 'answer' },
        },
        {
          type: 'Action.Submit',
          title: 'Share Q&A to conversation',
          associatedInputs: 'none',
          data: { action: COMMAND_CARD_ACTION, op: 'share', commandId, mode: 'qa' },
        },
      );
    } else {
      actions.push({
        type: 'Action.Submit',
        title: 'Send to conversation',
        style: 'positive',
        associatedInputs: 'none',
        data: { action: COMMAND_CARD_ACTION, op: 'share', commandId },
      });
    }
  }
  actions.push(...extraFooterActions);
  if (actions.length) {
    blocks.push({
      type: 'ActionSet',
      spacing: 'Medium',
      separator: true,
      actions,
    });
  }
  if (showShare && shared) {
    blocks.push({
      type: 'TextBlock',
      text: '✓ Shared to this conversation',
      size: 'Small',
      color: 'Good',
      wrap: true,
      spacing: 'Small',
    });
  }
  return blocks;
}

/** Trim the duplicate plain-text Models/Efforts/Tiers catalog lines from the
 *  `/model` Adaptive Card body when interactive chips already display them.
 *  Full `reply.text` remains untouched for Console and `Send to conversation`. */
function formatCommandCardBodyText(
  commandName: string,
  text: string,
  preformatted: boolean | undefined,
  actions: readonly CommandQuickAction[],
): string {
  if (commandName === 'model' && actions.some(a => a.group === 'Models')) {
    const kept = text
      .split(/\r?\n/)
      .filter(line => !/^(?:Models:|Efforts:|Tiers:|\/model\s+<id>)/i.test(line.trim()));
    const compact = kept.join('\n').replace(/\n{3,}/g, '\n\n').trim();
    if (compact) return compact;
  }
  return formatCardText(text, preformatted);
}

function formatCardText(text: string, preformatted?: boolean): string {
  if (!preformatted) return text;
  const fence = '`'.repeat(Math.max(3, ...[...text.matchAll(/`+/g)].map(match => match[0].length + 1)));
  return `${fence}\n${text}\n${fence}`;
}

function wrapCard(body: Record<string, unknown>[]): Record<string, unknown> {
  return {
    type: 'AdaptiveCard',
    $schema: 'http://adaptivecards.io/schemas/adaptive-card.json',
    version: '1.4',
    msteams: { width: 'Full' },
    body,
  };
}

export interface BuildCommandCardInput {
  commandId: string;
  commandName: string;
  commandDisplay: string;
  reply: Pick<TeamsCommandReply, 'ok' | 'text' | 'markdown' | 'preformatted' | 'quickActions' | 'shareable' | 'shared'>;
  isSharedConversation: boolean;
}

/**
 * Build either a single all-in-one private Adaptive Card (`card`) or, when the
 * text + buttons exceed Teams' 24 KB card limit, a compact follow-up
 * `actionCard` that pairs with normal text chunks.
 *
 * Returns `{}` when there are no interactive buttons and sharing is unavailable,
 * preserving plain-text rendering for non-interactive outputs.
 */
export function buildCommandCards(input: BuildCommandCardInput): {
  card?: Record<string, unknown>;
  actionCard?: Record<string, unknown>;
} {
  const actions = input.reply.quickActions ?? [];
  const showShare = input.isSharedConversation && !!input.reply.shareable;
  if (!actions.length && !showShare) return {};

  const header: Record<string, unknown> = {
    type: 'TextBlock',
    text: `\`${input.commandDisplay}\` · ${input.isSharedConversation ? 'Private to you' : 'Command'}`,
    size: 'Small',
    isSubtle: true,
    wrap: true,
  };

  const makeCards = (trimmedActions: readonly CommandQuickAction[]) => {
    const { bodyBlocks, footerActions } = buildQuickActionBlocks(trimmedActions, input.commandId);
    const footerBlocks = buildFooterBlocks(input.commandName, input.commandId, showShare, input.reply.shared, footerActions);
    const fullCard = wrapCard([
      header,
      {
        type: 'TextBlock',
        text: formatCommandCardBodyText(input.commandName, input.reply.text, input.reply.preformatted, trimmedActions),
        wrap: true,
        spacing: 'Small',
      },
      ...bodyBlocks,
      ...footerBlocks,
    ]);
    const actionCard = wrapCard([
      header,
      ...bodyBlocks,
      ...footerBlocks,
    ]);
    return { fullCard, actionCard };
  };

  let trimmed = actions;
  let built = makeCards(trimmed);
  if (Buffer.byteLength(JSON.stringify(built.fullCard), 'utf8') <= MAX_CARD_BYTES) {
    return { card: built.fullCard };
  }
  while (trimmed.length > 0 && Buffer.byteLength(JSON.stringify(built.actionCard), 'utf8') > MAX_CARD_BYTES) {
    trimmed = trimmed.slice(0, Math.max(0, Math.floor(trimmed.length * 0.75)));
    built = makeCards(trimmed);
  }
  if (Buffer.byteLength(JSON.stringify(built.actionCard), 'utf8') <= MAX_CARD_BYTES) {
    return { actionCard: built.actionCard };
  }
  return {};
}

export function buildCancelledCommandCard(commandDisplay: string): Record<string, unknown> {
  return wrapCard([
    {
      type: 'TextBlock',
      text: `\`${commandDisplay}\` · Cancelled`,
      size: 'Small',
      isSubtle: true,
      wrap: true,
    },
    {
      type: 'TextBlock',
      text: 'Cancelled. No changes were made.',
      wrap: true,
      spacing: 'Small',
    },
  ]);
}

export function buildCommandFallbackResultCard(
  commandDisplay: string,
  reply: Pick<TeamsCommandReply, 'ok' | 'text' | 'preformatted'>,
  isSharedConversation: boolean,
): Record<string, unknown> {
  return buildCommandTextChunkCards(commandDisplay, reply, isSharedConversation)[0]!;
}

/**
 * Split a command's text output into one or more private Adaptive Cards, each
 * guaranteed to fit within Teams' 24 KB card limit without truncating content.
 * Used when a quick-action click produces a >23 KB result (before sending the
 * follow-up `actionCard`) or a plain non-interactive result.
 */
export function buildCommandTextChunkCards(
  commandDisplay: string,
  reply: Pick<TeamsCommandReply, 'ok' | 'text' | 'preformatted'>,
  isSharedConversation: boolean,
): Record<string, unknown>[] {
  const MAX_CHUNK_CHARS = 12_000;
  const rawChunks: string[] = [];
  let remaining = reply.text;
  while (remaining.length > MAX_CHUNK_CHARS) {
    let end = remaining.lastIndexOf('\n', MAX_CHUNK_CHARS);
    if (end < 1) end = MAX_CHUNK_CHARS;
    else end += 1;
    if (/[\uD800-\uDBFF]/.test(remaining[end - 1]!)) end -= 1;
    rawChunks.push(remaining.slice(0, end));
    remaining = remaining.slice(end);
  }
  if (remaining || rawChunks.length === 0) rawChunks.push(remaining);

  const scope = isSharedConversation ? 'Private to you' : 'Command';
  const cards: Record<string, unknown>[] = [];
  for (let i = 0; i < rawChunks.length; i++) {
    let piece = rawChunks[i]!;
    const suffix = rawChunks.length > 1 ? ` (${i + 1}/${rawChunks.length})` : '';
    const build = (chunkText: string) => wrapCard([
      {
        type: 'TextBlock',
        text: `\`${commandDisplay}\` · ${scope}${suffix}`,
        size: 'Small',
        isSubtle: true,
        wrap: true,
      },
      {
        type: 'TextBlock',
        text: formatCardText(chunkText, reply.preformatted),
        ...(reply.ok ? {} : { color: 'Attention' }),
        wrap: true,
        spacing: 'Small',
      },
    ]);
    // Multi-byte UTF-8 text (e.g. CJK/emoji) can exceed 23 KB even below 12k chars; split cleanly if needed.
    while (piece.length > 1 && Buffer.byteLength(JSON.stringify(build(piece)), 'utf8') > MAX_CARD_BYTES) {
      let half = Math.floor(piece.length / 2);
      if (/[\uD800-\uDBFF]/.test(piece[half - 1]!)) half -= 1;
      rawChunks.splice(i + 1, 0, piece.slice(half));
      piece = piece.slice(0, half);
    }
    cards.push(build(piece));
  }
  // Re-stamp part numbers cleanly if multi-byte splitting increased the total count.
  if (cards.length > 1) {
    cards.forEach((card, index) => {
      const body = card.body as Record<string, unknown>[];
      body[0] = {
        ...body[0],
        text: `\`${commandDisplay}\` · ${scope} (${index + 1}/${cards.length})`,
      };
    });
  }
  return cards;
}

export function formatSharedCommandMessage(input: {
  commandName: string;
  commandText: string;
  reply: Pick<TeamsCommandReply, 'text' | 'preformatted'>;
  mode?: 'answer' | 'qa';
}): string {
  const body = formatCardText(input.reply.text, input.reply.preformatted);
  if (input.commandName === 'btw' || input.commandName === 'ask') {
    if (input.mode === 'qa') {
      const question = input.commandText.replace(/^\/(?:btw|ask)\s+/i, '').trim();
      if (question) {
        const quoted = question.split(/\r?\n/).map(line => `> ${line}`).join('\n');
        return `**Shared from \`/btw\`**\n\n${quoted}\n\n${body}`;
      }
    }
    return `**Shared from \`/btw\`**\n\n${body}`;
  }
  return `**Shared from \`${input.commandText}\`**\n\n${body}`;
}

// ---- Card action payload validation ----

const RunPayload = z.object({
  action: z.literal(COMMAND_CARD_ACTION),
  op: z.literal('run'),
  command: z.string().min(1).max(2048),
  sourceCommandId: z.string().min(1).max(128),
}).strict();

const SharePayload = z.object({
  action: z.literal(COMMAND_CARD_ACTION),
  op: z.literal('share'),
  commandId: z.string().min(1).max(128),
  mode: z.enum(['answer', 'qa']).optional(),
}).strict();

const CancelPayload = z.object({
  action: z.literal(COMMAND_CARD_ACTION),
  op: z.literal('cancel'),
  sourceCommandId: z.string().min(1).max(128),
}).strict();

const NoopPayload = z.object({
  action: z.literal(COMMAND_CARD_ACTION),
  op: z.literal('noop'),
}).strict();

const CommandCardActionSchema = z.discriminatedUnion('op', [
  RunPayload,
  SharePayload,
  CancelPayload,
  NoopPayload,
]);

export type CommandCardActionPayload = z.infer<typeof CommandCardActionSchema>;

export function isCommandCardAction(value: unknown): boolean {
  return !!value && typeof value === 'object' && 'action' in value
    && (value as { action?: unknown }).action === COMMAND_CARD_ACTION;
}

export function parseCommandCardAction(value: unknown): CommandCardActionPayload | null {
  const parsed = CommandCardActionSchema.safeParse(value);
  return parsed.success ? parsed.data : null;
}
