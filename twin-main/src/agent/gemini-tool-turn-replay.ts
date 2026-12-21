// Copyright (c) Microsoft Corporation.
// Licensed under the MIT License.

// Workaround for upstream GitHub Copilot CAPI /chat/completions <-> gemini-4-neon
// history replay bug (#1435): when an assistant turn contains both text and
// tool_calls, upstream drops assistant.content on subsequent replay, causing
// gemini-4-neon to repeat its earlier <reply>/answer on every tool-calling turn.
//
// Observes main-session assistant.message events for affected models and, when
// the first tool call from that step completes (success or failure), injects a
// bounded `additionalContext` note via onPostToolUse / onPostToolUseFailure.
// Non-affected models receive zero injection and untouched hook output.
//
// Remove this module and its worker wiring once upstream fixes /chat/completions
// replay or routes Gemini through the Interactions API.

import type {
  SessionEvent,
  SessionHookOptions,
} from '@microsoft/copilot-sdk';
import { parseAssistantMessages } from './response-envelope.js';

type SessionHookHandlers = NonNullable<SessionHookOptions['handlers']>;
type PostToolOutput = Exclude<Awaited<ReturnType<NonNullable<SessionHookHandlers['onPostToolUse']>>>, void>;
type PostToolFailureOutput = Exclude<Awaited<ReturnType<NonNullable<SessionHookHandlers['onPostToolUseFailure']>>>, void>;

const AFFECTED_MODELS = new Set(['gemini-4-neon']);
const MAX_REPLAY_EXCERPT_CHARS = 500;
const MAX_PENDING_CALLS = 64;
const MAX_SEEN_EVENT_KEYS = 64;

interface PendingReplayEntry {
  note: string;
  callIds: string[];
}

export function isGeminiToolTurnReplayModel(model?: string | null): boolean {
  return !!model && AFFECTED_MODELS.has(model.trim().toLowerCase());
}

function extractAssistantContent(content: unknown): string {
  if (typeof content === 'string') return content.trim();
  if (!Array.isArray(content)) return '';
  const parts: string[] = [];
  for (const block of content) {
    if (block && typeof block === 'object' && (block as { type?: unknown }).type === 'text') {
      const text = (block as { text?: unknown }).text;
      if (typeof text === 'string' && text.length > 0) parts.push(text);
    }
  }
  return parts.join('').trim();
}

function extractVisibleTurnText(rawText: string): { text: string; explicitEnvelope: boolean } | null {
  const ops = parseAssistantMessages(rawText);
  if (ops.length === 0) return null;
  const parts: string[] = [];
  let explicitEnvelope = false;
  for (const { envelope, parseMode } of ops) {
    if (envelope.type === 'silent') continue;
    if (parseMode === 'envelope') explicitEnvelope = true;
    if (envelope.type === 'send') {
      const body = typeof envelope.content === 'string'
        ? envelope.content.trim()
        : envelope.content.fallbackText.trim();
      if (body) parts.push(body);
    } else if (envelope.type === 'edit') {
      const body = envelope.mode === 'full'
        ? (typeof envelope.content === 'string' ? envelope.content.trim() : envelope.content.fallbackText.trim())
        : envelope.replace.trim();
      if (body) parts.push(body);
    }
  }
  const combined = parts.join('\n').trim();
  return combined ? { text: combined, explicitEnvelope } : null;
}

export function formatGeminiReplayContext(text: string, explicitEnvelope: boolean): string {
  const excerpt = text.length > MAX_REPLAY_EXCERPT_CHARS
    ? `${text.slice(0, MAX_REPLAY_EXCERPT_CHARS)}… (${text.length} chars total)`
    : text;
  const noun = explicitEnvelope ? 'message' : 'text';
  const action = explicitEnvelope ? 'repeat or re-emit that earlier message' : 'repeat that earlier text';
  return `[Twin history replay workaround (#1435): Your previous assistant ${noun} on this tool-calling step was already emitted: ${JSON.stringify(excerpt)}. It may be hidden from replayed conversation history on this model. Do not ${action}; continue normally with new progress or the final answer.]`;
}

function mergeAdditionalContext<T extends PostToolOutput | PostToolFailureOutput>(
  prior: T | void,
  note: string,
): T {
  const existing = prior?.additionalContext?.trim();
  const additionalContext = existing ? `${existing}\n\n${note}` : note;
  return { ...(prior ?? {}), additionalContext } as T;
}

// ponytail: bounded toolCallId FIFO map instead of duplicating worker turn-boundary
// state machines; SDK toolCallIds are unique per call, so aborted/uncompleted calls
// cannot collide with subsequent turns and are evicted by the 64-entry cap or reset.
export class GeminiToolTurnReplayTracker {
  private model: string | undefined;
  private readonly pendingByCallId = new Map<string, PendingReplayEntry>();
  private readonly seenEventKeys = new Set<string>();

  setModel(model?: string | null): void {
    this.model = typeof model === 'string' && model.trim() ? model.trim() : undefined;
    if (!isGeminiToolTurnReplayModel(this.model)) this.pendingByCallId.clear();
  }

  observe(event: SessionEvent): void {
    if ((event as { agentId?: string }).agentId) return;
    const type = String(event.type);
    const data = (event as { data?: Record<string, unknown> }).data;
    if (!data) return;

    if (type === 'session.start' || type === 'session.resume') {
      const model = typeof data.selectedModel === 'string'
        ? data.selectedModel
        : typeof data.model === 'string' ? data.model : undefined;
      if (model) this.setModel(model);
      return;
    }

    if (type === 'session.model_change') {
      const model = typeof data.newModel === 'string'
        ? data.newModel
        : typeof data.model === 'string' ? data.model : undefined;
      if (model) this.setModel(model);
      return;
    }

    if (type !== 'assistant.message') return;
    if (!isGeminiToolTurnReplayModel(this.model)) return;

    const toolRequests = Array.isArray(data.toolRequests) ? data.toolRequests : [];
    const callIds: string[] = [];
    for (const req of toolRequests) {
      const id = req && typeof req === 'object' ? (req as { toolCallId?: unknown }).toolCallId : undefined;
      if (typeof id === 'string' && id.length > 0 && !callIds.includes(id)) callIds.push(id);
    }
    if (callIds.length === 0) return;

    const eventKey = (typeof event.id === 'string' && event.id)
      || (typeof data.messageId === 'string' && data.messageId)
      || callIds[0]!;
    if (this.seenEventKeys.has(eventKey)) return;
    this.rememberEventKey(eventKey);

    const rawText = extractAssistantContent(data.content);
    if (!rawText) return;

    const visible = extractVisibleTurnText(rawText);
    if (!visible) return;

    const entry: PendingReplayEntry = {
      note: formatGeminiReplayContext(visible.text, visible.explicitEnvelope),
      callIds,
    };
    for (const id of callIds) this.pendingByCallId.set(id, entry);
    this.trimPending();
  }

  consume(toolCallId?: string, agentId?: string): string | undefined {
    if (agentId || !toolCallId || !isGeminiToolTurnReplayModel(this.model) || this.pendingByCallId.size === 0) {
      return undefined;
    }
    const entry = this.pendingByCallId.get(toolCallId);
    if (!entry) return undefined;
    for (const id of entry.callIds) this.pendingByCallId.delete(id);
    return entry.note;
  }

  clearPending(): void {
    this.pendingByCallId.clear();
  }

  resetSession(model?: string | null): void {
    this.model = typeof model === 'string' && model.trim() ? model.trim() : undefined;
    this.pendingByCallId.clear();
    this.seenEventKeys.clear();
  }

  wrapHooks(hooks: SessionHookOptions | undefined, isStale: () => boolean): SessionHookOptions {
    const inherited = hooks?.handlers;
    return {
      ...hooks,
      handlers: {
        ...inherited,
        onPostToolUse: async (input, invocation) => {
          const prior = await inherited?.onPostToolUse?.(input, invocation);
          if (isStale()) return prior;
          const note = this.consume(input.toolCallId, input.agentId);
          return note ? mergeAdditionalContext<PostToolOutput>(prior, note) : prior;
        },
        onPostToolUseFailure: async (input, invocation) => {
          const prior = await inherited?.onPostToolUseFailure?.(input, invocation);
          if (isStale()) return prior;
          const note = this.consume(input.toolCallId, input.agentId);
          return note ? mergeAdditionalContext<PostToolFailureOutput>(prior, note) : prior;
        },
      },
    };
  }

  private rememberEventKey(key: string): void {
    this.seenEventKeys.add(key);
    while (this.seenEventKeys.size > MAX_SEEN_EVENT_KEYS) {
      const oldest = this.seenEventKeys.values().next().value;
      if (oldest === undefined) break;
      this.seenEventKeys.delete(oldest);
    }
  }

  private trimPending(): void {
    while (this.pendingByCallId.size > MAX_PENDING_CALLS) {
      const oldest = this.pendingByCallId.keys().next().value;
      if (oldest === undefined) break;
      this.pendingByCallId.delete(oldest);
    }
  }
}
