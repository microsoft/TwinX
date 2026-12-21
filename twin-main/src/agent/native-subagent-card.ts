// Copyright (c) Microsoft Corporation.
// Licensed under the MIT License.

import type { SessionEvent } from '@microsoft/copilot-sdk';
import { randomUUID } from 'node:crypto';
import { z } from 'zod';
import { getLogger } from '../log.js';
import { channelScopeId, isPendingChannelThread, type ConversationsRepo } from '../repo/conversations.js';
import type { BotMessagesRepo } from '../repo/bot-messages.js';
import type { EventsRepo, EventRow } from '../repo/events.js';
import type { MessageOutput } from '../message-output.js';
import type { RelayClient, OwnerTargetedCardOpts } from '../relay-client.js';
import type { ProgressVisibility, ProgressTrackerSetting } from '../config.js';
import type { NativeAgentTask } from './native-agent-tasks.js';
import {
  formatCompactionPhaseStatus,
  formatModelRetryPhaseStatus,
  isMainModelFailureEvent,
  parseNonNegativeRetryAttempt,
  parseSafeHttpStatusCode,
} from './turn-stall-notice.js';

const log = getLogger('native-subagent-card');

export interface TrackerRelay {
  ownerAadId?: string;
  visibility?: ProgressVisibility;
  sendActivity(req: {
    conversationId: string; serviceUrl: string; tenantId?: string; conversationName?: string;
    activity: Record<string, unknown>;
  }): Promise<{ messageId?: string; error?: { code: string; message: string; retryAfterMs?: number } }>;
  updateActivity(req: {
    conversationId: string; messageId: string; serviceUrl: string; tenantId?: string;
    conversationName?: string; activity: Record<string, unknown>;
  }): Promise<{ messageId?: string; error?: { code: string; message: string; retryAfterMs?: number } }>;
  deleteActivity?(req: {
    conversationId: string; messageId: string; serviceUrl: string; tenantId?: string;
    conversationName?: string;
  }): Promise<{ messageId?: string; error?: { code: string; message: string } }>;
}

function trackerTarget(conversations: Pick<ConversationsRepo, 'get'>, conversationId: string) {
  const conv = conversations.get(conversationId);
  if (!conv) {
    log.warn('progress destination unavailable', { conversationId });
    throw new Error('Progress destination is unavailable.');
  }
  let chatThread: OwnerTargetedCardOpts['chatThread'];
  if (conv.chatParentId) {
    if (!conv.teamsChatId || !conv.chatRootMessageId) throw new Error('Progress chat thread has no confirmed root.');
    chatThread = { chatId: conv.teamsChatId, rootMessageId: conv.chatRootMessageId };
  }
  return { conversationId: conv.chatParentId ?? conv.id, ...(chatThread ? { chatThread } : {}) };
}

export function publicTrackerRelay(
  relay: () => Pick<MessageOutput, 'sendActivity' | 'updateActivity'> & Partial<Pick<MessageOutput, 'deleteActivity'>>,
  conversations: Pick<ConversationsRepo, 'get'>,
  ownerAadId: string,
): TrackerRelay {
  return {
    ownerAadId, visibility: 'public',
    sendActivity: input => relay().sendActivity({ ...input, ...trackerTarget(conversations, input.conversationId) }),
    updateActivity: input => relay().updateActivity({ ...input, ...trackerTarget(conversations, input.conversationId) }),
    deleteActivity: input => {
      const target = relay();
      if (typeof target.deleteActivity !== 'function') {
        return Promise.resolve({ error: { code: 'RELAY_UPGRADE_REQUIRED', message: 'Public card deletion is unavailable.' } });
      }
      return target.deleteActivity({ ...input, ...trackerTarget(conversations, input.conversationId) });
    },
  };
}

export function trackerCardRef(relay: TrackerRelay, kind: 'subagent' | 'main-agent' | 'native-subagent', id: string): string {
  if (!relay.ownerAadId) return `${kind}:${id}`;
  const audience = relay.visibility === 'public' ? 'public' : 'owner';
  return kind === 'subagent' ? `${audience}-subagent:${relay.ownerAadId}:${id}`
    : `${audience}:${relay.ownerAadId}:${kind}:${id}`;
}

export function ownerOnlyTrackerRelay(
  relay: () => Pick<RelayClient, 'sendOwnerTargetedCard' | 'updateOwnerTargetedCard'>
    & Partial<Pick<RelayClient, 'deleteOwnerTargetedCard'>>,
  conversations: Pick<ConversationsRepo, 'get'>,
  ownerAadId: string,
): TrackerRelay {
  const request = (input: { conversationId: string; activity: Record<string, unknown> }): OwnerTargetedCardOpts => {
    const card = z.object({
      attachments: z.array(z.object({
        contentType: z.literal('application/vnd.microsoft.card.adaptive'),
        content: z.record(z.string(), z.unknown()),
      })).length(1),
    }).parse(input.activity).attachments[0]!.content;
    return {
      ...trackerTarget(conversations, input.conversationId), card, notifyOwner: false,
    };
  };
  return {
    ownerAadId, visibility: 'owner',
    sendActivity: input => relay().sendOwnerTargetedCard(request(input)),
    updateActivity: input => relay().updateOwnerTargetedCard({ ...request(input), messageId: input.messageId }),
    deleteActivity: input => {
      const target = relay();
      if (typeof target.deleteOwnerTargetedCard !== 'function') {
        return Promise.resolve({ error: { code: 'RELAY_UPGRADE_REQUIRED', message: 'Private card deletion is unavailable.' } });
      }
      return target.deleteOwnerTargetedCard({ ...trackerTarget(conversations, input.conversationId), messageId: input.messageId });
    },
  };
}
export const MAIN_AGENT_STOP_ACTION = 'mainAgentStop';
export const MAIN_AGENT_DEFAULT_TITLE = 'Main agent';
const MAIN_AGENT_TITLE_MAX = 60;
const MAIN_AGENT_STOP_UUID_RE = /^[\da-f]{8}-[\da-f]{4}-[\da-f]{4}-[\da-f]{4}-[\da-f]{12}$/i;
const OUTPUT_MAX = 4_000;
const INTERIM_LINES = 5;
const TOOL_MAX = 5;
const MAIN_TOOL_MAX = 8;
const MAIN_CARD_TOOL_DELAY_MS = 35_000;
const MAIN_CARD_THINKING_DELAY_MS = 50_000;
const MAIN_BOOKKEEPING_TOOLS = new Set(['record_authorization', 'task_complete']);
const MAIN_REPLY_TAG_RE = /<reply(?:\s|>)/i;
const MAIN_REPLY_TAIL_MAX = 16;
const EDIT_MIN_MS = 10_000;
const MAIN_EDIT_MIN_MS = 20_000;
const RATE_LIMIT_DEFAULT_MS = 15_000;
const RATE_LIMIT_MAX_MS = 120_000;
const MAIN_CARD_RECONCILE_MAX_AGE_MS = 30 * 24 * 60 * 60 * 1_000;
const PRIOR_MAIN_CARD_CLEANUP_MAX_PER_PASS = 10;
const PRIOR_MAIN_CARD_CLEANUP_MAX_CONSECUTIVE_ERRORS = 3;
const UNCLEANED_MAIN_MESSAGE_IDS_MAX = 1_000;
const SKIPPABLE_CARD_POST_ERRORS = new Set([
  'NO_THREAD_REF',
  'NO_CONVERSATION_REF',
  'FORBIDDEN',
  'INVALID_REQUEST',
  'RELAY_UPGRADE_REQUIRED',
]);

class CardDeliveryError extends Error {
  constructor(message: string, readonly rateLimited = false, readonly retryAfterMs?: number) {
    super(message);
  }
}

export function isMainAgentStopCardAction(value: unknown): boolean {
  return !!value && typeof value === 'object' && !Array.isArray(value)
    && 'action' in value && (value as { action?: unknown }).action === MAIN_AGENT_STOP_ACTION;
}

export function parseMainAgentStopCardAction(value: unknown): { turnId: string } | null {
  if (!isMainAgentStopCardAction(value)) return null;
  const turnId = (value as { turnId?: unknown }).turnId;
  if (typeof turnId !== 'string' || !MAIN_AGENT_STOP_UUID_RE.test(turnId)) return null;
  return { turnId };
}

function limitOutput(text: string, fromEnd = false): string {
  if (text.length <= OUTPUT_MAX) return text;
  const chars = Array.from(text);
  return (fromEnd ? chars.slice(-OUTPUT_MAX) : chars.slice(0, OUTPUT_MAX)).join('');
}

export function sanitizeMainAgentTitle(
  text: string | null | undefined,
  maxChars = MAIN_AGENT_TITLE_MAX,
): string | undefined {
  if (!text) return undefined;
  const cleaned = text
    .replace(/[\u0000-\u001F\u007F]+/g, ' ')
    .replace(/\s+/g, ' ')
    .trim();
  if (!cleaned) return undefined;
  if (maxChars < 1) return undefined;
  const chars = Array.from(cleaned.slice(0, 2 * maxChars + 1));
  if (chars.length <= maxChars) return cleaned;
  return `${chars.slice(0, maxChars - 1).join('').trimEnd()}\u2026`;
}

export function formatMainAgentTaskTitle(
  text: string | null | undefined,
  maxChars = MAIN_AGENT_TITLE_MAX,
): string | undefined {
  if (!text) return undefined;
  // Bound work for long pasted transcripts and incomplete markup.
  let s = text.slice(0, 4096);
  for (;;) {
    const next = s.replace(/^\s*<at\b[^>]*>[\s\S]*?<\/at>[\t ,，:：;；]*/i, '');
    if (next === s) break;
    s = next;
  }
  const cleaned = s
    .replace(/<at\b[^>]*>[\s\S]*?<\/at>/gi, ' ')
    .replace(/!\[[^\]\r\n]*\]\([^)\r\n]*\)/g, ' ')
    .replace(/\[((?:\\[^\r\n]|[^\\\]\r\n])+)\]\([^)\r\n]*\)/g, (_, label: string) => label.replace(/\\([\\[\]])/g, '$1'))
    .replace(/\[image(?::[^\]\r\n]*)?\]/gi, ' ')
    .replace(/<(https?:\/\/[^>\s]+)>/gi, '$1')
    .replace(/<\/?[a-zA-Z][^>]*>/g, ' ')
    .replace(/&(amp|lt|gt|quot|#39|apos|nbsp);/gi, (entity) => ({
      '&amp;': '&',
      '&lt;': '<',
      '&gt;': '>',
      '&quot;': '"',
      '&#39;': "'",
      '&apos;': "'",
      '&nbsp;': ' ',
    })[entity.toLowerCase()] ?? ' ')
    .replace(/```[^\s`]*|~~~[^\s~]*/g, ' ')
    .replace(/`([^`\r\n]+)`/g, '$1')
    .replace(/^[\t ]{0,3}(?:#{1,6}\s+|>\s*|(?:[-*+]|\d+\.)\s+)/gm, '')
    .replace(/\*\*([^*\r\n]+)\*\*/g, '$1')
    .replace(/~~([^~\r\n]+)~~/g, '$1')
    .replace(/(^|[\s([{"'“‘])__([^_\r\n]+)__(?=$|[\s.,!?;:)\]}"'”’])/g, (full, pre: string, inner: string) =>
      /^\s|\s$/.test(inner) ? full : `${pre}${inner}`)
    .replace(/(^|[\s([{"'“‘])\*([^*\r\n]+)\*(?=$|[\s.,!?;:)\]}"'”’])/g, (full, pre: string, inner: string) =>
      /^\s|\s$/.test(inner) ? full : `${pre}${inner}`)
    .replace(/(^|[\s([{"'“‘])_([^_\r\n]+)_(?=$|[\s.,!?;:)\]}"'”’])/g, (full, pre: string, inner: string) =>
      /^\s|\s$/.test(inner) ? full : `${pre}${inner}`);
  return sanitizeMainAgentTitle(cleaned, maxChars);
}

function parseMainAgentCardMeta(
  ref: string | null,
): { audience: 'owner' | 'public' | 'default'; ownerAadId?: string; callId: string } | null {
  if (!ref) return null;
  if (ref.startsWith('main-agent:') && ref.length > 'main-agent:'.length) {
    return { audience: 'default', callId: ref.slice('main-agent:'.length) };
  }
  const match = /^(owner|public):([^:]+):main-agent:(.+)$/.exec(ref);
  if (!match) return null;
  return { audience: match[1] as 'owner' | 'public', ownerAadId: match[2], callId: match[3]! };
}

function parseMainAgentCardRef(ref: string | null): 'owner' | 'public' | 'default' | null {
  return parseMainAgentCardMeta(ref)?.audience ?? null;
}

function extractReconcileCardMeta(
  row: { text: string; replyEventId: string },
  events: Partial<Pick<EventsRepo, 'get'>>,
): { name: string; model: string; description: string } {
  let name = row.text.endsWith(': running') ? row.text.slice(0, -': running'.length).trim() : '';
  let model = '—';
  let description = MAIN_AGENT_DEFAULT_TITLE;
  const ev = typeof events.get === 'function' ? events.get(row.replyEventId) : undefined;
  if (ev) {
    if (!name && ev.text?.endsWith(': running')) name = ev.text.slice(0, -': running'.length).trim();
    try {
      const raw = JSON.parse(ev.rawJson) as {
        activity?: { attachments?: Array<{ content?: { body?: Array<{ columns?: Array<{ items?: Array<{ text?: string }> }> }> } }> };
      };
      const cols = raw?.activity?.attachments?.[0]?.content?.body?.[0]?.columns;
      const modelText = cols?.[2]?.items?.[0]?.text;
      if (typeof modelText === 'string' && modelText.trim()) model = modelText.trim();
      const titleText = cols?.[1]?.items?.[0]?.text;
      if (typeof titleText === 'string' && titleText.trim()) {
        const trimmedTitle = titleText.trim();
        if (!name) name = trimmedTitle.split(' · ')[0]!.trim();
        const prefix = `${name.replace(/\s+/g, ' ')} · `;
        if (trimmedTitle.startsWith(prefix)) {
          description = sanitizeMainAgentTitle(trimmedTitle.slice(prefix.length)) ?? MAIN_AGENT_DEFAULT_TITLE;
        }
      }
    } catch { /* keep fallback metadata */ }
  }
  return { name: name || 'Twin', model, description };
}

function isCompletedMainCardText(text: string): boolean {
  return text.endsWith(': completed') || text === 'Turn completed.';
}

interface NativeAgentTool {
  callId: string;
  title: string;
  summary?: string;
  timestamp?: string;
  progress?: string;
  status: 'running' | 'completed' | 'failed';
}

export interface NativeAgentCard {
  conversationId: string;
  callId: string;
  name: string;
  model: string;
  status: 'running' | 'completed' | 'failed' | 'aborted';
  output: string;
  description?: string;
  tools?: NativeAgentTool[];
  messageId?: string;
  target?: string;
  diagnostic?: boolean;
  visibility?: ProgressVisibility;
  main?: { startedAt: number; lastActivityAt?: number; stopping?: boolean; phaseStatus?: string };
}

export type MainTurnFlushResult =
  | { ok: true; action: 'posted' | 'refreshed'; visibility: ProgressVisibility }
  | { ok: false; reason: 'no-active-turn' | 'unavailable' | 'turn-ended' }
  | { ok: false; reason: 'transport-unavailable' | 'skipped'; error: string }
  | { ok: false; reason: 'delivery-failed'; error: string; retryScheduled: boolean };

type TrackedAgentCard = NativeAgentCard & {
  relay?: TrackerRelay;
  armed: boolean;
  forceImmediatePost?: boolean;
  forceRefresh?: boolean;
  lastSkipError?: string;
  tools: NativeAgentTool[]; timer?: NodeJS.Timeout; queued: Promise<void>;
  hiddenToolIds: Set<string>;
  mainSilentSince: number; mainReplyStreaming: boolean; mainReplyTail: string;
  mainCompacting: boolean; mainRetryCount: number;
  lastPostedAt: number; lastPostedOutput: string; lastPostedModel: string; lastPostedTools: string;
  lastPostedPhaseStatus: string;
  lastPostedStopping: boolean;
  failures: number; nextAttemptAt: number; retryTimer?: NodeJS.Timeout;
};

function clock(timestamp?: string): string {
  const date = timestamp ? new Date(timestamp) : undefined;
  return date && Number.isFinite(date.getTime()) ? date.toLocaleTimeString('en-GB', { hour12: false }) : '';
}

export function composeNativeAgentCard(card: NativeAgentCard): Record<string, unknown> {
  if (card.visibility === 'public') {
    card = { ...card, tools: card.tools?.map(({ progress: _, ...tool }) => tool),
      ...(card.main
        ? { description: MAIN_AGENT_DEFAULT_TITLE }
        : { output: `Sub-agent ${card.status}.` }),
    };
  }
  const output = card.status === 'running'
    ? (limitOutput(card.output, true).split('\n').slice(-INTERIM_LINES).join('\n') || 'Waiting for output…')
    : (limitOutput(card.output) || 'No output.');
  const stopping = !!card.main?.stopping && card.status === 'running';
  const status = stopping ? 'STOPPING' : card.status.toUpperCase();
  const badgeStyle = stopping ? 'Warning'
    : { running: 'Informative', completed: 'Good', failed: 'Attention', aborted: 'Warning' }[card.status];
  const progress = card.status === 'running'
    ? { type: 'ProgressBar', spacing: 'Small',
        fallback: { type: 'TextBlock', text: 'In progress', size: 'Small', isSubtle: true, spacing: 'Small' } }
    : null;
  const hasTools = !!card.tools?.length;
  const currentTool = card.tools?.filter(tool => tool.status === 'running').at(-1);
  const current = card.status !== 'running' ? `Turn ${card.status}.`
    : stopping ? 'Stopping turn…'
    : card.main?.phaseStatus ? card.main.phaseStatus
    : currentTool ? `${currentTool.title}${currentTool.summary ? ` — ${currentTool.summary}` : ''}${currentTool.progress ? `\n${currentTool.progress}` : ''}`
    : 'Waiting for the next execution step.';
  const hideTitle = card.main ? 'Hide work record' : card.diagnostic ? 'Hide progress' : 'Hide text';
  const showTitle = card.main ? 'Show work record' : card.diagnostic ? 'Show progress' : 'Show text';
  const collapsed = !!card.main && card.status === 'completed';
  const showStopAction = !!card.main && card.status === 'running' && !stopping && card.visibility === 'owner';
  const textTargets = [...(hasTools ? ['nativeAgentTools'] : []), 'nativeAgentOutput', 'nativeAgentTextOpen', 'nativeAgentTextClosed'];
  return {
    type: 'message',
    attachments: [{
      contentType: 'application/vnd.microsoft.card.adaptive',
      content: {
        type: 'AdaptiveCard',
        $schema: 'http://adaptivecards.io/schemas/adaptive-card.json',
        version: '1.6',
        msteams: { width: 'Full' },
        body: [
          { type: 'ColumnSet', spacing: 'None', columns: [
            { type: 'Column', width: 'auto', verticalContentAlignment: 'Center', items: [
              { type: 'Icon', name: 'WindowNew', size: 'XSmall', fallback: { type: 'TextBlock', text: '🤖', size: 'Small', spacing: 'None' } },
            ] },
            { type: 'Column', width: 'stretch', verticalContentAlignment: 'Center', items: [
              { type: 'TextBlock',
                text: `${card.name.replace(/\s+/g, ' ').slice(0, 100)}${card.description ? ` · ${card.description.replace(/\s+/g, ' ').slice(0, 200)}` : ''}`,
                size: 'Small', weight: 'Bolder', wrap: false, spacing: 'None' },
            ] },
            { type: 'Column', width: 'auto', verticalContentAlignment: 'Center', items: [
              { type: 'Badge', text: card.model.slice(0, 80), style: 'Accent', appearance: 'Tint', size: 'Medium',
                fallback: { type: 'TextBlock', text: card.model.slice(0, 80), size: 'Small', spacing: 'None' } },
            ] },
            { type: 'Column', width: 'auto', verticalContentAlignment: 'Center', items: [
              { type: 'Badge', text: status, style: badgeStyle, appearance: 'Tint', size: 'Medium',
                fallback: { type: 'TextBlock', text: status, size: 'Small', spacing: 'None' } },
            ] },
          ] },
          ...(progress ? [progress] : []),
          ...(card.main ? [
            { type: 'TextBlock', text: `Current activity · ${current}`, wrap: true, weight: 'Bolder', spacing: 'Default',
              ...(collapsed ? { isVisible: false } : {}) },
          ] : []),
          { type: 'ColumnSet', id: 'nativeAgentTextOpen', ...(collapsed ? { isVisible: false } : {}), spacing: 'Default',
            selectAction: { type: 'Action.ToggleVisibility', title: hideTitle, targetElements: textTargets },
            columns: [{ type: 'Column', width: 'auto', items: [
              { type: 'TextBlock', text: `⌃ ${hideTitle}`, color: 'Accent', size: 'Small', spacing: 'None' },
            ] }] },
          { type: 'ColumnSet', id: 'nativeAgentTextClosed', ...(collapsed ? {} : { isVisible: false }), spacing: 'Default',
            selectAction: { type: 'Action.ToggleVisibility', title: showTitle, targetElements: textTargets },
            columns: [{ type: 'Column', width: 'auto', items: [
              { type: 'TextBlock', text: `⌄ ${showTitle}`, color: 'Accent', size: 'Small', spacing: 'None' },
            ] }] },
          ...(hasTools ? [{ type: 'TextBlock', id: 'nativeAgentTools', ...(collapsed ? { isVisible: false } : {}),
            text: (card.tools ?? []).slice(card.main ? -MAIN_TOOL_MAX : -TOOL_MAX).map((tool) => {
              const mark = tool.status === 'running' ? '●' : tool.status === 'completed' ? '✓' : '✗';
              const time = clock(tool.timestamp);
              return `${time ? `${time} ` : ''}${mark} ${tool.title}${tool.summary && tool.summary !== tool.title ? ` · ${tool.summary}` : ''}${tool.progress ? `\n  ${tool.progress}` : ''}`;
            }).join('\n'), fontType: card.main ? 'Default' : 'Monospace', size: 'Small', wrap: true, spacing: 'Default' }] : []),
          { type: 'TextBlock', id: 'nativeAgentOutput', ...(collapsed ? { isVisible: false } : {}),
            text: output, fontType: 'Monospace', size: 'Small',
            wrap: true, spacing: 'Default', ...(hasTools ? { separator: true } : {}),
            ...(card.status === 'running' ? { maxLines: INTERIM_LINES } : {}) },
        ],
        ...(card.main ? {
          actions: showStopAction ? [{
            type: 'Action.Submit',
            title: 'Stop',
            style: 'destructive',
            associatedInputs: 'none',
            data: { action: MAIN_AGENT_STOP_ACTION, turnId: card.callId },
          }] : [],
        } : {}),
      },
    }],
  };
}

interface Deps {
  relay: TrackerRelay;
  publicRelay?: TrackerRelay;
  visibility?: (setting: Exclude<ProgressTrackerSetting, 'subagent-tracker'>, conversationId?: string) => ProgressVisibility;
  conversations: ConversationsRepo;
  botMessages: BotMessagesRepo;
  events: EventsRepo;
  cardTarget: (conversationId: string) => string | 'drop';
  shouldTrack: (conversationId: string) => boolean;
  onEventAppended?: (conversationId: string, row: EventRow) => void;
  intervalMs?: number;
  now?: () => number;
}

export class NativeSubAgentCardTracker {
  private readonly calls = new Map<string, TrackedAgentCard>();
  private readonly descriptions = new Map<string, { text: string; diagnostic?: boolean }>();
  private readonly agents = new Map<string, {
    agentId?: string; callId: string; name: string; model: string;
    description?: string; diagnostic?: boolean; started?: boolean;
    messageId?: string; lastIdleSince?: string; skippedCallId?: string;
  }>();
  private readonly intervalMs: number;
  private readonly now: () => number;
  private disposed = false;
  private reconcilingMainCards: Promise<number> | null = null;
  private reconcileMainCardsAgain = false;
  private readonly unreconcilableMainMessageIds = new Set<string>();
  private readonly uncleanedMainMessageIds = new Set<string>();
  private readonly priorCardCleanups = new Map<string, Promise<void>>();

  constructor(private readonly deps: Deps) {
    this.intervalMs = deps.intervalMs ?? 5_000;
    this.now = deps.now ?? Date.now;
  }

  onTasks(conversationId: string, tasks: NativeAgentTask[]): void {
    if (!this.deps.shouldTrack(conversationId)) return;
    for (const task of tasks) {
      const agentKey = `${conversationId}\0${task.toolCallId}`;
      if (this.descriptions.get(agentKey)?.diagnostic || this.agents.get(agentKey)?.diagnostic) continue;
      let agent = this.agents.get(agentKey);
      const displayName = ((task.displayName || task.agentType).replace(/\s+Agent$/i, '').trim()
        || task.agentType).slice(0, 100);
      const model = (task.resolvedModel ?? task.model ?? agent?.model ?? '—').slice(0, 80);
      if (!agent) {
        agent = {
          agentId: task.id, callId: task.toolCallId,
          name: displayName, model,
          description: task.description?.trim().slice(0, 200) ?? '',
        };
        this.agents.set(agentKey, agent);
      } else {
        agent.agentId = task.id;
        if (task.resolvedModel || task.model) agent.model = model;
      }
      if (task.status === 'idle' && task.idleSince) {
        if (task.idleSince === agent.lastIdleSince) continue;
        agent.lastIdleSince = task.idleSince;
      }
      const key = `${conversationId}\0${agent.callId}`;
      const card = this.calls.get(key);
      if (task.status !== 'running' && agent.skippedCallId === agent.callId) agent.skippedCallId = undefined;
      if (!card || card.status !== 'running' || task.status === 'running') continue;
      const terminalStatus = task.status === 'idle' ? 'completed' : task.status === 'cancelled' ? 'aborted' : task.status;
      card.model = agent.model;
      const fallback = terminalStatus === 'failed'
        ? 'Sub-agent failed. Inspect the SDK log for details.' : card.output;
      card.output = limitOutput(task.error || task.latestResponse || task.result || fallback);
      this.finishCard(key, card, terminalStatus);
    }
  }

  trackDiagnosis(conversationId: string, callId: string): () => void {
    const key = `${conversationId}\0${callId}`;
    this.descriptions.set(key, { text: 'Read-only investigation', diagnostic: true });
    return () => this.descriptions.delete(key);
  }

  startMainTurn(
    conversationId: string,
    name: string,
    model: string,
    title?: string,
    options?: { armed?: boolean },
  ): string | undefined {
    if (this.deps.conversations.getEffective(conversationId)?.enabled !== 1) return;
    const callId = randomUUID();
    const now = this.now();
    const description = sanitizeMainAgentTitle(title) ?? MAIN_AGENT_DEFAULT_TITLE;
    if (options?.armed === false) {
      const key = `${conversationId}\0${callId}`;
      this.calls.set(key, {
        conversationId, callId, name: name.slice(0, 100), description,
        model, status: 'running', output: '',
        main: { startedAt: now },
        armed: false,
        tools: [], hiddenToolIds: new Set(),
        mainSilentSince: now, mainReplyStreaming: false, mainReplyTail: '',
        mainCompacting: false, mainRetryCount: 0,
        lastPostedAt: 0, lastPostedOutput: '', lastPostedModel: '', lastPostedTools: '',
        lastPostedPhaseStatus: '',
        lastPostedStopping: false,
        failures: 0, nextAttemptAt: 0, queued: Promise.resolve(),
      });
      return callId;
    }
    const target = this.deps.cardTarget(conversationId);
    if (target === 'drop') return;
    this.startCard({
      conversationId, callId, target, name: name.slice(0, 100), description,
      model, status: 'running', output: '',
      main: { startedAt: now },
    });
    return callId;
  }

  async enableAndFlushMainTurn(conversationId: string): Promise<MainTurnFlushResult> {
    let foundKey: string | undefined;
    let card: TrackedAgentCard | undefined;
    for (const [key, entry] of this.calls) {
      if (entry.conversationId === conversationId && entry.main && entry.status === 'running') {
        foundKey = key;
        card = entry;
        break;
      }
    }
    if (!foundKey || !card) return { ok: false, reason: 'no-active-turn' };
    if (this.deps.conversations.getEffective(conversationId)?.enabled !== 1) {
      return { ok: false, reason: 'unavailable' };
    }
    const target = card.target ?? this.deps.cardTarget(conversationId);
    if (target === 'drop') return { ok: false, reason: 'unavailable' };
    if (!card.armed) {
      const visibility = this.deps.visibility?.('main-agent-tracker', conversationId);
      const relay = visibility === 'public' ? this.deps.publicRelay : this.deps.relay;
      if (!relay) {
        return { ok: false, reason: 'transport-unavailable', error: 'Public progress transport is unavailable.' };
      }
      const resolvedVisibility = relay.visibility ?? visibility ?? card.visibility;
      card.relay = relay;
      card.target = target;
      card.visibility = resolvedVisibility;
      if (resolvedVisibility === 'public') card.description = MAIN_AGENT_DEFAULT_TITLE;
      card.armed = true;
      const key = foundKey;
      card.timer = setInterval(() => this.queue(key), this.intervalMs);
    }
    const key = foundKey;
    const activeCard = card;
    if (activeCard.retryTimer) {
      clearTimeout(activeCard.retryTimer);
      activeCard.retryTimer = undefined;
    }
    let outcome: MainTurnFlushResult = { ok: false, reason: 'turn-ended' };
    activeCard.queued = activeCard.queued.then(async () => {
      if (this.calls.get(key) !== activeCard || activeCard.status !== 'running') {
        outcome = { ok: false, reason: 'turn-ended' };
        return;
      }
      activeCard.forceImmediatePost = true;
      activeCard.forceRefresh = true;
      activeCard.lastSkipError = undefined;
      activeCard.nextAttemptAt = 0;
      const attemptStatus = activeCard.status;
      try {
        const result = await this.publish(activeCard);
        activeCard.failures = 0;
        activeCard.nextAttemptAt = 0;
        if (result === 'posted') {
          outcome = { ok: true, action: 'posted', visibility: activeCard.visibility ?? 'owner' };
        } else if (result === 'updated') {
          outcome = { ok: true, action: 'refreshed', visibility: activeCard.visibility ?? 'owner' };
        } else if (result === 'skipped') {
          outcome = {
            ok: false,
            reason: 'skipped',
            error: activeCard.lastSkipError ?? 'Progress card delivery was skipped by Teams.',
          };
        } else {
          outcome = { ok: false, reason: 'turn-ended' };
        }
      } catch (err) {
        activeCard.forceRefresh = false;
        if (attemptStatus === 'running' && activeCard.status !== 'running') {
          log.warn('stale running card edit failed after terminal transition', {
            conversationId: activeCard.conversationId, callId: activeCard.callId,
            status: activeCard.status, err: (err as Error).message,
          });
          outcome = { ok: false, reason: 'turn-ended' };
          return;
        }
        outcome = {
          ok: false,
          reason: 'delivery-failed',
          error: err instanceof Error ? err.message : String(err),
          retryScheduled: activeCard.status === 'running',
        };
        throw err;
      }
    }).catch((err) => {
      this.handlePublishError(key, activeCard, err);
    });
    await activeCard.queued;
    return outcome;
  }

  onMainVisibleReply(conversationId: string): void {
    const now = this.now();
    for (const card of this.calls.values()) {
      if (card.conversationId !== conversationId || !card.main || card.status !== 'running') continue;
      card.mainSilentSince = now;
      card.mainReplyStreaming = false;
      card.mainReplyTail = '';
    }
  }

  onMainEvent(conversationId: string, callId: string, event: SessionEvent): void {
    const key = `${conversationId}\0${callId}`;
    const card = this.calls.get(key);
    if (!card?.main || card.status !== 'running' || event.agentId) return;
    if ('parentToolCallId' in event.data && event.data.parentToolCallId) return;
    if (event.type.startsWith('subagent.')) return;
    const prevPhaseStatus = card.main.phaseStatus;
    if (event.type === 'session.compaction_start') {
      card.mainCompacting = true;
      card.mainReplyStreaming = false;
      card.mainReplyTail = '';
      card.main.phaseStatus = formatCompactionPhaseStatus(event.data);
      if (card.messageId && card.main.phaseStatus !== prevPhaseStatus) this.queue(key);
      return;
    }
    if (event.type === 'session.compaction_complete') {
      card.mainCompacting = false;
      card.main.phaseStatus = undefined;
      if (card.messageId && card.main.phaseStatus !== prevPhaseStatus) this.queue(key);
      return;
    }
    if (event.type === 'model.call_failure') {
      if (!isMainModelFailureEvent(event) || card.mainCompacting) return;
      card.mainRetryCount += 1;
      const retryAttempt = parseNonNegativeRetryAttempt(event.data.retryAttempt);
      const attempt = retryAttempt !== undefined
        ? Math.max(card.mainRetryCount, retryAttempt + 1)
        : card.mainRetryCount;
      const statusCode = parseSafeHttpStatusCode(event.data.statusCode);
      card.mainReplyStreaming = false;
      card.mainReplyTail = '';
      card.main.phaseStatus = formatModelRetryPhaseStatus(attempt, statusCode);
      if (card.messageId && card.main.phaseStatus !== prevPhaseStatus) this.queue(key);
      return;
    }
    if (event.type === 'assistant.message_delta' && event.data.deltaContent) {
      const combined = card.mainReplyTail + event.data.deltaContent;
      if (MAIN_REPLY_TAG_RE.test(combined)) card.mainReplyStreaming = true;
      card.mainReplyTail = combined.slice(-MAIN_REPLY_TAIL_MAX);
      if (!card.mainCompacting) {
        card.main.phaseStatus = undefined;
        card.mainRetryCount = 0;
      }
    } else if (event.type === 'assistant.message') {
      card.mainReplyTail = '';
      const hasSubstantiveToolRequest = (event.data.toolRequests ?? [])
        .some(request => !MAIN_BOOKKEEPING_TOOLS.has(request.name));
      if (hasSubstantiveToolRequest) card.mainReplyStreaming = false;
      else if (event.data.content && MAIN_REPLY_TAG_RE.test(event.data.content)) card.mainReplyStreaming = true;
      else if (!(event.data.toolRequests?.length)) card.mainReplyStreaming = false;
      if (!card.mainCompacting) {
        card.main.phaseStatus = undefined;
        card.mainRetryCount = 0;
      }
    } else if (event.type === 'tool.execution_start') {
      if (!MAIN_BOOKKEEPING_TOOLS.has(event.data.toolName)) {
        card.mainReplyStreaming = false;
        card.mainReplyTail = '';
        if (!card.mainCompacting) {
          card.main.phaseStatus = undefined;
          card.mainRetryCount = 0;
        }
      }
    } else if (event.type === 'assistant.reasoning' || event.type === 'assistant.reasoning_delta') {
      if (event.type === 'assistant.reasoning') {
        card.mainReplyStreaming = false;
        card.mainReplyTail = '';
      }
      if (!card.mainCompacting) {
        card.main.phaseStatus = undefined;
        card.mainRetryCount = 0;
      }
    } else if (event.type === 'assistant.turn_start') {
      card.mainReplyStreaming = false;
      card.mainReplyTail = '';
    } else if (event.type === 'assistant.usage') {
      const usageData = event.data as { interactionType?: unknown; finishReason?: unknown };
      const nonMain = usageData.interactionType === 'conversation-subagent'
        || usageData.interactionType === 'conversation-compaction'
        || usageData.interactionType === 'conversation-background'
        || usageData.interactionType === 'conversation-sampling';
      if (!nonMain && usageData.finishReason !== 'error' && !card.mainCompacting) {
        card.main.phaseStatus = undefined;
        card.mainRetryCount = 0;
      }
    }
    if (card.messageId && card.main.phaseStatus !== prevPhaseStatus) this.queue(key);
    // Ignore assistant.intent: CLI emits session-wide sql todos on refresh,
    // which can surface stale titles from earlier turns.
    if (event.type === 'session.model_change') card.model = event.data.newModel;
    else if (event.type === 'session.error') {
      this.finishMainTurn(conversationId, callId, 'failed');
      return;
    }
    this.applyContentEvent(card, event);
  }

  finishMainTurn(conversationId: string, callId: string, status: 'completed' | 'failed' | 'aborted'): void {
    const key = `${conversationId}\0${callId}`;
    const card = this.calls.get(key);
    if (!card?.main || card.status !== 'running') return;
    if (!card.armed) {
      this.calls.delete(key);
      return;
    }
    card.main.phaseStatus = undefined;
    card.mainCompacting = false;
    card.mainRetryCount = 0;
    card.output = status === 'completed' ? 'Turn completed.'
      : status === 'failed' ? 'Turn failed. See this conversation for details.' : 'Turn stopped.';
    this.finishCard(key, card, status);
  }

  findActiveOwnerMainCard(input: {
    turnId: string;
    replyToId: string;
    matchesConversation: (targetConversationId: string) => boolean;
  }): { conversationId: string; callId: string; target: string; messageId: string; stopping: boolean } | null {
    for (const card of this.calls.values()) {
      if (!card.main || card.callId !== input.turnId) continue;
      if (card.visibility !== 'owner' || card.status !== 'running') return null;
      if (!card.messageId || card.messageId !== input.replyToId) return null;
      const target = card.target ?? card.conversationId;
      if (!input.matchesConversation(target)) return null;
      return {
        conversationId: card.conversationId,
        callId: card.callId,
        target,
        messageId: card.messageId,
        stopping: !!card.main.stopping,
      };
    }
    return null;
  }

  setMainTurnStopping(conversationId: string, callId: string, stopping: boolean): void {
    const key = `${conversationId}\0${callId}`;
    const card = this.calls.get(key);
    if (!card?.main || card.status !== 'running' || !!card.main.stopping === stopping) return;
    card.main.stopping = stopping;
    card.nextAttemptAt = 0;
    this.queue(key);
  }

  private startCard(input: NativeAgentCard): void {
    const key = `${input.conversationId}\0${input.callId}`;
    if (this.calls.has(key)) return;
    const visibility = input.diagnostic ? 'owner'
      : this.deps.visibility?.(input.main ? 'main-agent-tracker' : 'copilot-subagent-tracker', input.conversationId);
    const relay = visibility === 'public' ? this.deps.publicRelay : this.deps.relay;
    if (!relay) throw new Error('Public progress transport is unavailable.');
    const resolvedVisibility = relay.visibility ?? visibility ?? input.visibility;
    const card: TrackedAgentCard = {
      ...input, relay, armed: true, visibility: resolvedVisibility,
      ...(input.main && resolvedVisibility === 'public' ? { description: MAIN_AGENT_DEFAULT_TITLE } : {}),
      tools: [], hiddenToolIds: new Set(),
      mainSilentSince: input.main?.startedAt ?? this.now(), mainReplyStreaming: false, mainReplyTail: '',
      mainCompacting: false, mainRetryCount: 0,
      lastPostedAt: 0, lastPostedOutput: '', lastPostedModel: '', lastPostedTools: '',
      lastPostedPhaseStatus: '',
      lastPostedStopping: false,
      failures: 0, nextAttemptAt: 0, queued: Promise.resolve(),
      timer: setInterval(() => this.queue(key), this.intervalMs),
    };
    this.calls.set(key, card);
    this.queue(key);
  }

  onEvent(conversationId: string, event: SessionEvent): void {
    // Older persisted events can still carry the v1 attribution field.
    const parentToolCallId = event.data && 'parentToolCallId' in event.data && typeof event.data.parentToolCallId === 'string'
      ? event.data.parentToolCallId : undefined;
    if (!event.agentId && event.type === 'tool.execution_start' && event.data.toolName === 'task') {
      const args = event.data.arguments;
      const description = args && typeof args === 'object' && !Array.isArray(args) ? args.description : undefined;
      if (typeof description === 'string' && description.trim() && this.deps.shouldTrack(conversationId)) {
        const key = `${conversationId}\0${event.data.toolCallId}`;
        if (!this.descriptions.has(key)) this.descriptions.set(key, { text: description.trim().slice(0, 200) });
      }
      return;
    }
    if (!event.agentId && event.type === 'tool.execution_complete' && !parentToolCallId) {
      this.descriptions.delete(`${conversationId}\0${event.data.toolCallId}`);
      return;
    }
    if (event.type === 'subagent.started') {
      const callId = event.data.toolCallId;
      if (!callId) return;
      const key = `${conversationId}\0${callId}`;
      const expected = this.descriptions.get(key);
      if (!this.deps.shouldTrack(conversationId) && !expected?.diagnostic) return;
      if (expected?.diagnostic && this.deps.conversations.getEffective(conversationId)?.enabled !== 1) return;
      const existing = this.agents.get(key);
      if (existing?.started || this.calls.has(key)) return;
      const name = expected?.diagnostic ? 'Twin diagnosis'
        : ((event.data.agentDisplayName || event.data.agentName).replace(/\s+Agent$/i, '').trim() || event.data.agentName).slice(0, 100);
      const model = (event.data.model || '—').slice(0, 80);
      const description = expected?.text ?? existing?.description ?? '';
      this.agents.set(key, {
        agentId: event.agentId ?? existing?.agentId, callId, name, model, description,
        diagnostic: expected?.diagnostic, started: true, lastIdleSince: existing?.lastIdleSince,
      });
      this.startCard({
        conversationId, callId, name, description,
        diagnostic: expected?.diagnostic, model,
        status: 'running' as const,
        output: expected?.diagnostic ? 'Diagnosis is running in the background. You can continue using this conversation.' : '',
      });
      this.descriptions.delete(key);
      return;
    }

    // SDK agentId can identify the child session rather than its parent task call.
    const eventCallId = event.type === 'subagent.completed' || event.type === 'subagent.failed' ? event.data.toolCallId
      : event.type === 'assistant.message' || event.type === 'assistant.message_delta'
        || event.type === 'tool.execution_start' || event.type === 'tool.execution_complete' || event.type === 'tool.execution_progress'
        ? parentToolCallId : undefined;
    const directKey = eventCallId ? `${conversationId}\0${eventCallId}`
      : event.agentId ? `${conversationId}\0${event.agentId}` : undefined;
    const agentEntry = directKey && this.agents.has(directKey)
      ? [directKey, this.agents.get(directKey)!] as const
      : event.agentId ? [...this.agents.entries()].find(([key, agent]) =>
        key.startsWith(`${conversationId}\0`) && agent.agentId === event.agentId)
      : undefined;
    if (!agentEntry) return;
    const [agentKey, agent] = agentEntry;
    const rootCallId = agentKey.slice(conversationId.length + 1);
    const key = `${conversationId}\0${agent.callId}`;
    const card = this.calls.get(key);

    if (!agent.diagnostic && event.type === 'user.message' && event.data.messageId
      && (event.data.delivery === 'idle' || event.data.delivery === 'queued')) {
      const messageId = event.data.messageId;
      if (agent.messageId === messageId) return;
      if (!agent.messageId && agent.skippedCallId === agent.callId) {
        agent.messageId = messageId;
        agent.skippedCallId = undefined;
        return;
      }
      if (agent.messageId || !card) {
        // A queued/idle message starts a new run, even if its predecessor's final snapshot was coalesced.
        if (card?.status === 'running') {
          this.finishCard(key, card, 'completed');
        }
        agent.callId = `${rootCallId}:${messageId}`;
        agent.skippedCallId = undefined;
        if (this.deps.shouldTrack(conversationId)) {
          this.startCard({
            conversationId, callId: agent.callId,
            name: agent.name, description: agent.description ?? '',
            model: agent.model, status: 'running', output: '',
          });
        }
      }
      agent.messageId = messageId;
      return;
    }

    if (event.type === 'subagent.completed' || event.type === 'subagent.failed') {
      if (agent.callId === rootCallId && agent.skippedCallId === rootCallId) agent.skippedCallId = undefined;
      if (agent.diagnostic && !card) this.agents.delete(agentKey);
    }
    if (!card || card.status !== 'running') return;
    if (event.type === 'assistant.message' && event.data.originatingMessageId
      && agent.messageId && event.data.originatingMessageId !== agent.messageId) return;

    this.applyContentEvent(card, event);
    agent.model = card.model;
    if (event.type === 'subagent.completed' || event.type === 'subagent.failed') {
      if (agent.callId !== rootCallId) return; // Initial dispatch lifecycle only.
      if (agent.diagnostic) this.agents.delete(agentKey);
      const cancelled = event.type === 'subagent.completed' && event.data.cancelled === true;
      const terminalStatus = cancelled ? 'aborted' : event.type === 'subagent.completed' ? 'completed' : 'failed';
      if (card.diagnostic) card.output = cancelled ? 'Diagnosis canceled.'
        : event.type === 'subagent.completed'
        ? 'Diagnosis completed. The findings return in this conversation.'
        : 'Diagnosis failed. Check the original conversation for details.';
      if (event.data.model) {
        card.model = event.data.model;
        agent.model = card.model;
      }
      if (event.type === 'subagent.failed' && !card.output) card.output = 'Sub-agent failed. Inspect the SDK log for details.';
      this.finishCard(key, card, terminalStatus);
    }
  }

  private applyContentEvent(card: TrackedAgentCard, event: SessionEvent): void {
    const maxTools = card.main ? MAIN_TOOL_MAX : TOOL_MAX;
    const progressOnly = !!card.main || card.diagnostic;
    if (event.type === 'assistant.message_delta' && event.data.deltaContent) {
      if (!progressOnly) card.output = limitOutput(card.output + event.data.deltaContent, true);
    } else if (event.type === 'assistant.message') {
      if (event.data.content && !progressOnly) card.output = limitOutput(event.data.content);
      if (event.data.model) card.model = event.data.model;
      for (const request of event.data.toolRequests ?? []) {
        if (card.main && MAIN_BOOKKEEPING_TOOLS.has(request.name)) {
          card.hiddenToolIds.add(request.toolCallId);
          continue;
        }
        const title = (card.diagnostic ? request.name : request.toolTitle?.trim() || request.name).slice(0, 100);
        const summary = card.diagnostic ? undefined : request.intentionSummary?.trim().slice(0, 200);
        const tool = card.tools.find((item) => item.callId === request.toolCallId);
        if (tool) { tool.title = title; tool.summary = summary ?? tool.summary; }
        else {
          card.tools.push({ callId: request.toolCallId, title, summary, status: 'running' });
          if (card.tools.length > maxTools) card.tools.shift();
        }
      }
    } else if (event.type === 'tool.execution_start' || event.type === 'tool.execution_complete') {
      if (card.main && event.type === 'tool.execution_start' && MAIN_BOOKKEEPING_TOOLS.has(event.data.toolName)) {
        card.hiddenToolIds.add(event.data.toolCallId);
      }
      if (card.hiddenToolIds.has(event.data.toolCallId)) return;
      const tool = card.tools.find((item) => item.callId === event.data.toolCallId);
      const toolStatus = event.type === 'tool.execution_start' ? 'running' : event.data.success ? 'completed' : 'failed';
      const args = event.type === 'tool.execution_start' ? event.data.arguments : undefined;
      const description = args && typeof args === 'object' && !Array.isArray(args) ? args.description : undefined;
      const summary = !card.diagnostic && typeof description === 'string' ? description.trim().slice(0, 200) : undefined;
      if (tool) {
        tool.status = toolStatus;
        tool.progress = undefined;
        if (event.type === 'tool.execution_start') {
          tool.timestamp = event.timestamp;
          tool.summary ??= summary;
        }
      } else {
        const title = event.type === 'tool.execution_start'
          ? card.diagnostic ? event.data.toolName : event.data.toolTitle || event.data.toolName
          : card.diagnostic ? 'Tool' : event.data.toolDescription?.name ?? 'Tool';
        card.tools.push({ callId: event.data.toolCallId, title: title.slice(0, 100), summary,
          timestamp: event.timestamp, status: toolStatus });
        if (card.tools.length > maxTools) card.tools.shift();
      }
      if (event.type === 'tool.execution_start' && event.data.model) card.model = event.data.model;
    } else if (event.type === 'tool.execution_progress' && !card.diagnostic) {
      const tool = card.tools.find(item => item.callId === event.data.toolCallId);
      if (tool) tool.progress = event.data.progressMessage.slice(0, 200);
    }
  }

  dispose(): void {
    this.disposed = true;
    this.reconcileMainCardsAgain = false;
    for (const card of this.calls.values()) {
      if (card.timer) clearInterval(card.timer);
      if (card.retryTimer) clearTimeout(card.retryTimer);
    }
    this.calls.clear();
    this.descriptions.clear();
    this.agents.clear();
    this.unreconcilableMainMessageIds.clear();
    this.uncleanedMainMessageIds.clear();
    this.priorCardCleanups.clear();
  }

  stopConversation(conversationId: string): void {
    for (const key of this.agents.keys()) {
      if (key.startsWith(`${conversationId}\0`)) this.agents.delete(key);
    }
    for (const key of this.descriptions.keys()) {
      if (key.startsWith(`${conversationId}\0`)) this.descriptions.delete(key);
    }
    for (const [key, card] of this.calls) {
      if (card.conversationId !== conversationId || card.status !== 'running') continue;
      if (!card.armed) {
        this.calls.delete(key);
        continue;
      }
      card.output = 'Conversation worker stopped.';
      this.finishCard(key, card, 'aborted');
    }
  }

  async reconcileRunningMainCards(): Promise<number> {
    if (this.disposed || typeof this.deps.botMessages.listRunningMainAgentCards !== 'function') return 0;
    if (this.reconcilingMainCards) {
      this.reconcileMainCardsAgain = true;
      return this.reconcilingMainCards;
    }
    let finished = false;
    let run: Promise<number> | null = null;
    run = (async () => {
      try {
        let totalReconciled = 0;
        do {
          this.reconcileMainCardsAgain = false;
          const rows = this.deps.botMessages.listRunningMainAgentCards(
            Math.max(0, this.now() - MAIN_CARD_RECONCILE_MAX_AGE_MS),
            50,
          );
          if (rows.length === 0) break;
          const activeMessageIds = new Set<string>();
          const activeCallIds = new Set<string>();
          for (const active of this.calls.values()) {
            if (active.messageId) activeMessageIds.add(active.messageId);
            if (active.main) activeCallIds.add(active.callId);
          }
          const unavailableScopes = new Set<string>();
          for (const row of rows) {
            if (this.disposed) break;
            if (this.unreconcilableMainMessageIds.has(row.messageId)) continue;
            const meta = parseMainAgentCardMeta(row.ref);
            if (!meta || activeMessageIds.has(row.messageId) || activeCallIds.has(meta.callId)) continue;
            const editRelay = meta.audience === 'public'
              ? this.deps.publicRelay
              : meta.audience === 'owner'
                ? (this.deps.relay.ownerAadId && this.deps.relay.ownerAadId !== meta.ownerAadId ? undefined : this.deps.relay)
                : (this.deps.relay.ownerAadId ? this.deps.publicRelay : this.deps.relay);
            if (!editRelay) continue;
            const conv = this.deps.conversations.get(row.conversationId);
            const effective = this.deps.conversations.getEffective(row.conversationId);
            if (!conv || !conv.serviceUrl.trim() || effective?.enabled !== 1) continue;
            const scopeKey = `${meta.audience}:${conv.chatParentId ? 'chatThread' : 'direct'}`;
            if (unavailableScopes.has(scopeKey)) continue;
            const { name, model, description } = extractReconcileCardMeta(row, this.deps.events);
            const activity = composeNativeAgentCard({
              conversationId: row.conversationId,
              callId: meta.callId,
              name,
              description,
              model,
              status: 'aborted',
              output: 'Turn stopped.',
              visibility: editRelay.visibility ?? (meta.audience === 'public' ? 'public' : meta.audience === 'owner' ? 'owner' : undefined),
              main: { startedAt: row.sentAt, lastActivityAt: row.editedAt ?? row.sentAt, stopping: false },
            });
            try {
              const result = await editRelay.updateActivity({
                conversationId: row.conversationId,
                messageId: row.messageId,
                serviceUrl: conv.serviceUrl,
                tenantId: conv.tenantId ?? undefined,
                conversationName: conv.displayName?.trim() || undefined,
                activity,
              });
              if (this.disposed) break;
              if (!result.error) {
                const storedText = editRelay.ownerAadId ? `${name}: aborted` : 'Turn stopped.';
                this.deps.botMessages.recordEdit(row.messageId, storedText);
                totalReconciled++;
                log.info('reconciled lingering main agent card', {
                  conversationId: row.conversationId, callId: meta.callId, messageId: row.messageId,
                });
              } else if (result.error.code === 'NOT_CONNECTED') {
                log.info('main agent card reconcile deferred (relay disconnected)', {
                  conversationId: row.conversationId, messageId: row.messageId,
                });
                break;
              } else if (result.error.code === 'RELAY_UPGRADE_REQUIRED') {
                unavailableScopes.add(scopeKey);
                log.info('main agent card reconcile deferred (relay capability unavailable)', {
                  conversationId: row.conversationId, messageId: row.messageId,
                  code: result.error.code, err: result.error.message,
                });
              } else if (SKIPPABLE_CARD_POST_ERRORS.has(result.error.code)) {
                this.unreconcilableMainMessageIds.add(row.messageId);
                log.info('lingering main agent card reconcile skipped', {
                  conversationId: row.conversationId, messageId: row.messageId,
                  code: result.error.code, err: result.error.message,
                });
              } else {
                log.warn('lingering main agent card reconcile failed', {
                  conversationId: row.conversationId, messageId: row.messageId,
                  code: result.error.code, err: result.error.message,
                });
              }
            } catch (err) {
              if (this.disposed) break;
              log.warn('lingering main agent card reconcile threw', {
                conversationId: row.conversationId, messageId: row.messageId,
                err: (err as Error).message,
              });
            }
          }
        } while (!this.disposed && this.reconcileMainCardsAgain);
        return totalReconciled;
      } finally {
        finished = true;
        if (this.reconcilingMainCards === run) this.reconcilingMainCards = null;
      }
    })();
    if (!finished) this.reconcilingMainCards = run;
    return run;
  }

  private finishCard(key: string, card: TrackedAgentCard, status: 'completed' | 'failed' | 'aborted'): void {
    card.status = status;
    if (card.main) card.main.stopping = false;
    if (card.timer) clearInterval(card.timer);
    if (card.retryTimer) {
      clearTimeout(card.retryTimer);
      card.retryTimer = undefined;
    }
    card.failures = 0;
    card.nextAttemptAt = 0;
    this.queue(key);
  }

  private handlePublishError(key: string, card: TrackedAgentCard, err: unknown): void {
    card.failures++;
    const rateLimited = err instanceof CardDeliveryError && err.rateLimited;
    const delay = rateLimited
      ? Math.min(RATE_LIMIT_MAX_MS, Math.max(this.intervalMs, err.retryAfterMs ?? RATE_LIMIT_DEFAULT_MS))
      : Math.min(60_000, this.intervalMs * 2 ** Math.min(card.failures - 1, 4));
    card.nextAttemptAt = Date.now() + delay;
    log.warn('card delivery failed', { conversationId: card.conversationId, callId: card.callId, failures: card.failures, retryMs: delay, ...(rateLimited ? { rateLimited: true } : {}), err: (err as Error).message });
    if (card.status !== 'running' && card.failures < 3) {
      if (card.retryTimer) clearTimeout(card.retryTimer);
      card.retryTimer = setTimeout(() => {
        card.retryTimer = undefined;
        card.nextAttemptAt = 0;
        this.queue(key);
      }, delay);
    } else if (card.status !== 'running') {
      this.calls.delete(key);
    }
  }

  private queue(key: string): void {
    const card = this.calls.get(key);
    if (!card || !card.armed) return;
    card.queued = card.queued.then(async () => {
      if (this.calls.get(key) !== card || Date.now() < card.nextAttemptAt) return;
      const attemptStatus = card.status;
      try {
        await this.publish(card);
        card.failures = 0;
        card.nextAttemptAt = 0;
      } catch (err) {
        if (attemptStatus === 'running' && card.status !== 'running') {
          log.warn('stale running card edit failed after terminal transition', {
            conversationId: card.conversationId, callId: card.callId,
            status: card.status, err: (err as Error).message,
          });
          return;
        }
        throw err;
      }
    }).catch((err) => {
      this.handlePublishError(key, card, err);
    });
  }

  private async publish(card: TrackedAgentCard): Promise<'posted' | 'updated' | 'skipped' | 'noop'> {
    if (!card.relay) return 'noop';
    const relay = card.relay;
    const key = `${card.conversationId}\0${card.callId}`;
    const ref = trackerCardRef(relay, card.main ? 'main-agent' : 'native-subagent', card.callId);
    const previous = this.deps.botMessages.findLatestByRef(ref);
    const messageId = card.messageId ?? previous?.messageId;
    if (card.main && !messageId) {
      const delayMs = card.tools.length > 0 || !!card.main.phaseStatus
        ? MAIN_CARD_TOOL_DELAY_MS : MAIN_CARD_THINKING_DELAY_MS;
      const quietMs = this.now() - card.mainSilentSince;
      const replyingWithoutRunningTool = card.mainReplyStreaming && !card.tools.some(tool => tool.status === 'running');
      if (card.status !== 'running' || (!card.forceImmediatePost && (quietMs < delayMs || replyingWithoutRunningTool))) {
        if (card.status !== 'running') this.calls.delete(key);
        return 'noop';
      }
    }
    const target = card.target ?? previous?.conversationId ?? this.deps.cardTarget(card.conversationId);
    if (target === 'drop') {
      if (card.status !== 'running') this.calls.delete(`${card.conversationId}\0${card.callId}`);
      return 'noop';
    }
    const conv = this.deps.conversations.get(target) ?? this.deps.conversations.getEffective(card.conversationId);
    if (card.diagnostic || card.main) {
      // Adoption can remove the provisional row while an in-flight edit delays this terminal publish.
      const source = this.deps.conversations.getEffective(card.conversationId)
        ?? (messageId && card.status !== 'running' && isPendingChannelThread(card.conversationId)
          && channelScopeId(card.conversationId) === channelScopeId(target)
          ? this.deps.conversations.getEffective(target) : null);
      if (source?.enabled !== 1) {
        if (card.timer) {
          clearInterval(card.timer);
          card.timer = undefined;
        }
        this.calls.delete(key);
        return 'noop';
      }
    }
    if (!conv || !conv.serviceUrl.trim()) throw new Error(`no Teams route for ${card.conversationId}`);
    if (card.main && card.status === 'running') {
      const done = card.tools.filter(tool => tool.status === 'completed').length;
      const failed = card.tools.filter(tool => tool.status === 'failed').length;
      const running = card.tools.filter(tool => tool.status === 'running').length;
      card.output = `Recent steps: ${done} completed${failed ? ` · ${failed} failed` : ''} · ${running} running`;
    }
    const { output, model, status } = card;
    const stopping = !!card.main?.stopping && status === 'running';
    const phaseStatus = card.main?.phaseStatus ?? '';
    const storedText = relay.ownerAadId ? `${card.name}: ${status}` : output;
    const tools = JSON.stringify(card.main
      ? card.tools.map(({ progress: _, ...tool }) => tool)
      : card.tools);
    const activity = composeNativeAgentCard(card);
    const base = {
      conversationId: target, serviceUrl: conv.serviceUrl,
      tenantId: conv.tenantId ?? undefined,
      conversationName: conv.displayName?.trim() || undefined,
      activity,
    };
    let outcome: 'posted' | 'updated';
    if (messageId) {
      const stoppingChanged = stopping !== card.lastPostedStopping;
      const forceRefresh = !!card.forceRefresh;
      const elapsed = this.now() - card.lastPostedAt;
      const editMinMs = card.main ? MAIN_EDIT_MIN_MS : EDIT_MIN_MS;
      if (card.status === 'running' && !stoppingChanged && !forceRefresh && (elapsed < editMinMs
        || (card.output === card.lastPostedOutput && card.model === card.lastPostedModel
          && tools === card.lastPostedTools && phaseStatus === card.lastPostedPhaseStatus))) return 'noop';
      card.forceRefresh = false;
      const result = await relay.updateActivity({ ...base, messageId });
      if (result.error) {
        throw new CardDeliveryError(
          `Teams card edit: ${result.error.code} ${result.error.message}`,
          result.error.code === 'RATE_LIMITED',
          result.error.retryAfterMs,
        );
      }
      card.messageId = messageId;
      card.target = target;
      card.lastPostedAt = this.now();
      card.lastPostedOutput = output;
      card.lastPostedModel = model;
      card.lastPostedTools = tools;
      card.lastPostedPhaseStatus = phaseStatus;
      card.lastPostedStopping = stopping;
      this.deps.botMessages.recordEdit(messageId, storedText);
      outcome = 'updated';
    } else {
      const result = await relay.sendActivity(base);
      if (result.error && SKIPPABLE_CARD_POST_ERRORS.has(result.error.code)) {
        card.forceImmediatePost = false;
        card.forceRefresh = false;
        card.lastSkipError = `${result.error.code}: ${result.error.message}`;
        if (card.timer) {
          clearInterval(card.timer);
          card.timer = undefined;
        }
        if (card.retryTimer) clearTimeout(card.retryTimer);
        this.calls.delete(key);
        if (!card.main && !card.diagnostic && card.status === 'running') {
          for (const [agentKey, agent] of this.agents) {
            if (agentKey.startsWith(`${card.conversationId}\0`) && agent.callId === card.callId) {
              agent.skippedCallId = card.callId;
            }
          }
        }
        log.info('skipping progress card', {
          conversationId: target, callId: card.callId,
          code: result.error.code, err: result.error.message,
        });
        return 'skipped';
      }
      if (result.error || !result.messageId) {
        const detail = result.error ? `${result.error.code} ${result.error.message}` : 'missing message ID';
        throw new CardDeliveryError(
          `Teams card post: ${detail}`,
          result.error?.code === 'RATE_LIMITED',
          result.error?.retryAfterMs,
        );
      }
      card.forceImmediatePost = false;
      card.forceRefresh = false;
      card.messageId = result.messageId;
      card.target = target;
      card.lastPostedAt = this.now();
      card.lastPostedOutput = output;
      card.lastPostedModel = model;
      card.lastPostedTools = tools;
      card.lastPostedPhaseStatus = phaseStatus;
      card.lastPostedStopping = stopping;
      const row = this.deps.events.append({
        conversationId: target, source: 'bot', actorKind: 'bot', actorName: 'Twin',
        kind: 'botPosted', text: `${card.name}: ${status}`,
        raw: { activity,
          ...(relay.ownerAadId && card.visibility !== 'public' ? { ownerOnly: true, notificationFor: ref } : {}),
          ...(card.main ? { mainAgentTurnId: card.callId } : { nativeSubAgentCallId: card.callId }) },
        fedToModel: 0,
      });
      this.deps.botMessages.record({ messageId: result.messageId, conversationId: target, replyEventId: row.id, text: storedText, ref });
      this.deps.onEventAppended?.(target, row);
      log.info(card.main ? 'main agent card posted' : 'native sub-agent card posted', { conversationId: target, callId: card.callId, messageId: result.messageId });
      if (card.main) {
        this.schedulePriorCompletedMainCardCleanup(target, conv, result.messageId, card.callId);
      }
      outcome = 'posted';
    }
    if (status !== 'running') this.calls.delete(key);
    return outcome;
  }

  private markPriorMainCardUncleanable(messageId: string): void {
    if (this.uncleanedMainMessageIds.size >= UNCLEANED_MAIN_MESSAGE_IDS_MAX) {
      const oldest = this.uncleanedMainMessageIds.values().next().value;
      if (oldest !== undefined) this.uncleanedMainMessageIds.delete(oldest);
    }
    this.uncleanedMainMessageIds.add(messageId);
  }

  private schedulePriorCompletedMainCardCleanup(
    target: string,
    conv: { serviceUrl: string; tenantId?: string | null; displayName?: string | null },
    keepMessageId: string,
    currentCallId: string,
  ): void {
    if (this.disposed) return;
    const prev = this.priorCardCleanups.get(target) ?? Promise.resolve();
    const next = prev
      .catch(() => {})
      .then(() => this.cleanupPriorCompletedMainCards(target, conv, keepMessageId, currentCallId))
      .catch((err) => {
        log.warn('prior main agent card cleanup failed', {
          conversationId: target, callId: currentCallId, err: (err as Error).message,
        });
      })
      .finally(() => {
        if (this.priorCardCleanups.get(target) === next) {
          this.priorCardCleanups.delete(target);
        }
      });
    this.priorCardCleanups.set(target, next);
  }

  private async cleanupPriorCompletedMainCards(
    target: string,
    conv: { serviceUrl: string; tenantId?: string | null; displayName?: string | null },
    keepMessageId: string,
    currentCallId: string,
  ): Promise<void> {
    if (this.disposed || typeof this.deps.botMessages.listMainAgentCards !== 'function') return;
    const activeIds = new Set<string>();
    for (const active of this.calls.values()) {
      if (active.messageId) activeIds.add(active.messageId);
    }
    const priorRows = this.deps.botMessages.listMainAgentCards(target, 50);
    const unavailableAudiences = new Set<'owner' | 'public' | 'default'>();
    let attempts = 0;
    let consecutiveFailures = 0;
    for (const old of priorRows) {
      if (this.disposed) break;
      if (old.messageId === keepMessageId || activeIds.has(old.messageId)) continue;
      if (this.uncleanedMainMessageIds.has(old.messageId)) continue;
      if (!isCompletedMainCardText(old.text)) continue;
      const audience = parseMainAgentCardRef(old.ref);
      if (!audience || unavailableAudiences.has(audience)) continue;
      const deleteRelay = audience === 'public' ? this.deps.publicRelay : this.deps.relay;
      if (!deleteRelay || typeof deleteRelay.deleteActivity !== 'function') {
        unavailableAudiences.add(audience);
        continue;
      }
      if (attempts >= PRIOR_MAIN_CARD_CLEANUP_MAX_PER_PASS) break;
      attempts++;
      try {
        const del = await deleteRelay.deleteActivity({
          conversationId: target,
          messageId: old.messageId,
          serviceUrl: conv.serviceUrl,
          tenantId: conv.tenantId ?? undefined,
          conversationName: conv.displayName?.trim() || undefined,
        });
        if (this.disposed) break;
        if (!del.error) {
          consecutiveFailures = 0;
          this.deps.botMessages.remove?.(old.messageId);
          log.info('prior completed main agent card deleted', {
            conversationId: target, callId: currentCallId, deletedMessageId: old.messageId, keepMessageId,
          });
        } else if (del.error.code === 'NOT_FOUND') {
          consecutiveFailures = 0;
          this.deps.botMessages.remove?.(old.messageId);
          log.info('prior completed main agent card already absent', {
            conversationId: target, callId: currentCallId, messageId: old.messageId, keepMessageId,
          });
        } else if (del.error.code === 'RELAY_UPGRADE_REQUIRED') {
          unavailableAudiences.add(audience);
          log.info('prior main agent card delete skipped', {
            conversationId: target, callId: currentCallId, messageId: old.messageId,
            code: del.error.code, err: del.error.message,
          });
        } else if (del.error.code === 'NOT_CONNECTED' || del.error.code === 'RATE_LIMITED') {
          log.info('prior main agent card delete deferred', {
            conversationId: target, callId: currentCallId, messageId: old.messageId,
            code: del.error.code, err: del.error.message,
          });
          break;
        } else {
          this.markPriorMainCardUncleanable(old.messageId);
          consecutiveFailures++;
          log.info('prior main agent card delete skipped', {
            conversationId: target, callId: currentCallId, messageId: old.messageId,
            code: del.error.code, err: del.error.message,
          });
          if (consecutiveFailures >= PRIOR_MAIN_CARD_CLEANUP_MAX_CONSECUTIVE_ERRORS) break;
        }
      } catch (err) {
        if (this.disposed) break;
        consecutiveFailures++;
        log.info('prior main agent card delete failed', {
          conversationId: target, callId: currentCallId, messageId: old.messageId,
          err: (err as Error).message,
        });
        if (consecutiveFailures >= PRIOR_MAIN_CARD_CLEANUP_MAX_CONSECUTIVE_ERRORS) break;
      }
    }
  }
}
