// Copyright (c) Microsoft Corporation.
// Licensed under the MIT License.

import { open, stat } from 'node:fs/promises';
import { homedir } from 'node:os';
import { isAbsolute, join, relative, resolve } from 'node:path';
import { stringifyDiagnostic } from '../diagnostic-redaction.js';

const CHUNK_SIZE = 64 * 1024;
const MAX_PAGE_BYTES = 8 * 1024 * 1024;
const MAX_APPEND_BYTES = 4 * 1024 * 1024;
const SESSION_ID = /^[A-Za-z0-9][A-Za-z0-9._-]{0,127}$/;

export type TranscriptBlock =
  | { id: string; kind: 'user'; timestamp?: string; text: string; attachments: unknown[] }
  | { id: string; kind: 'assistant'; timestamp?: string; text: string; incomplete?: boolean }
  | { id: string; kind: 'thinking'; timestamp?: string; text: string; incomplete?: boolean }
  | {
      id: string;
      kind: 'tool';
      timestamp?: string;
      toolCallId: string;
      name: string;
      mcpServerName?: string;
      input?: unknown;
      output?: string;
      error?: string;
      status: 'running' | 'completed' | 'error' | 'partial';
    }
  | { id: string; kind: 'status'; timestamp?: string; label: string; tone?: 'muted' | 'error' };

interface NativeEvent {
  type?: string;
  id?: string;
  timestamp?: string;
  data?: Record<string, unknown>;
}

interface FileIndex {
  size: number;
  mtimeMs: number;
  completeEnd: number;
  eventCount: number;
}

interface CursorPayload {
  v: 1;
  s: string;
  o: number;
}

export interface TranscriptPage {
  availability: 'ready' | 'waiting_for_session' | 'waiting_for_events';
  sessionId: string | null;
  source: 'events.jsonl';
  totalEvents: number;
  lastUpdated: number | null;
  blocks: TranscriptBlock[];
  beforeCursor: string | null;
  endCursor: string | null;
  hasMore: boolean;
  parseErrors: number;
  resetRequired?: boolean;
}

function encodeCursor(sessionId: string, offset: number): string {
  return Buffer.from(JSON.stringify({ v: 1, s: sessionId, o: offset } satisfies CursorPayload))
    .toString('base64url');
}

function decodeCursor(cursor: string, sessionId: string): number {
  let parsed: CursorPayload;
  try {
    parsed = JSON.parse(Buffer.from(cursor, 'base64url').toString('utf8')) as CursorPayload;
  } catch {
    throw new Error('INVALID_CURSOR');
  }
  if (parsed.v !== 1 || parsed.s !== sessionId || !Number.isSafeInteger(parsed.o) || parsed.o < 0) {
    throw new Error('INVALID_CURSOR');
  }
  return parsed.o;
}

function envValue(env: NodeJS.ProcessEnv, name: string): string | undefined {
  const key = Object.keys(env).find((candidate) => candidate.toLowerCase() === name.toLowerCase());
  return key ? env[key] : undefined;
}

function expandConfigDirectory(value: string, env: NodeJS.ProcessEnv): string {
  let expanded = value.replace(/%([^%]+)%/g, (match, name: string) => envValue(env, name) ?? match);
  if (/%[^%]+%/.test(expanded)) throw new Error('UNRESOLVED_CONFIG_VARIABLE');
  if (expanded === '~') expanded = homedir();
  else if (expanded.startsWith('~/') || expanded.startsWith('~\\')) {
    expanded = join(homedir(), expanded.slice(2));
  }
  return expanded;
}

export function resolveNativeTranscriptPath(
  sessionId: string,
  configDir?: string,
  env: NodeJS.ProcessEnv = process.env,
): string {
  if (!SESSION_ID.test(sessionId)) throw new Error('INVALID_SESSION_ID');
  const configuredRoot = configDir || envValue(env, 'COPILOT_CONFIG_DIR') || join(homedir(), '.copilot');
  const configRoot = resolve(expandConfigDirectory(configuredRoot, env));
  const sessionRoot = resolve(configRoot, 'session-state');
  const filePath = resolve(sessionRoot, sessionId, 'events.jsonl');
  const rel = relative(sessionRoot, filePath);
  if (!rel || rel.startsWith('..') || isAbsolute(rel)) throw new Error('INVALID_SESSION_PATH');
  return filePath;
}

function eventData(event: NativeEvent): Record<string, unknown> {
  return event.data && typeof event.data === 'object' ? event.data : {};
}

function contentText(value: unknown): string {
  if (typeof value === 'string') return value;
  if (!Array.isArray(value)) return '';
  return value
    .filter((part): part is { type?: string; text?: string } => !!part && typeof part === 'object')
    .filter((part) => part.type === 'text')
    .map((part) => part.text ?? '')
    .join('\n');
}

function assistantContent(value: unknown): { text: string; delivery: boolean } {
  const text = contentText(value);
  if (!text.trimStart().startsWith('{')) return { text, delivery: false };
  try {
    const envelope = JSON.parse(text) as { type?: unknown; content?: unknown };
    if (
      (envelope.type === 'send' || envelope.type === 'edit')
      && typeof envelope.content === 'string'
    ) {
      return { text: envelope.content, delivery: true };
    }
  } catch {
    // Normal markdown that happens to begin with "{".
  }
  return { text, delivery: false };
}

function resultText(value: unknown): string {
  if (value && typeof value === 'object' && !Array.isArray(value)) {
    const wrapper = value as Record<string, unknown>;
    if ('content' in wrapper) value = wrapper.content;
    else if ('detailedContent' in wrapper) value = wrapper.detailedContent;
  }
  if (typeof value === 'string') return value;
  if (value == null) return '';
  return JSON.stringify(value, null, 2);
}

function blockId(prefix: string, event: NativeEvent, fallback: number): string {
  return `${prefix}:${event.id ?? fallback}`;
}

export function projectNativeEvents(events: NativeEvent[]): TranscriptBlock[] {
  const blocks: Array<TranscriptBlock & { order: number }> = [];
  const tools = new Map<string, Extract<TranscriptBlock, { kind: 'tool' }> & { order: number }>();
  const deltas = new Map<string, { order: number; text: string }>();

  events.forEach((event, order) => {
    const type = String(event.type ?? '');
    const raw = eventData(event);
    const diagnostic = ['tool.execution_start', 'tool.execution_complete', 'session.error', 'model.call_failure'].includes(type);
    const data: Record<string, unknown> = diagnostic ? JSON.parse(stringifyDiagnostic(raw)) : raw;
    const messageKey = String(data.messageId ?? data.apiCallId ?? event.id ?? order);
    if (type === 'user.message') {
      blocks.push({
        id: blockId('user', event, order),
        kind: 'user',
        order,
        timestamp: event.timestamp,
        text: contentText(data.content),
        attachments: Array.isArray(data.attachments) ? data.attachments : [],
      });
      return;
    }
    if (type === 'assistant.message_delta' || type === 'assistant.streaming_delta') {
      const prior = deltas.get(messageKey);
      deltas.set(messageKey, {
        order: prior?.order ?? order,
        text: `${prior?.text ?? ''}${String(data.deltaContent ?? '')}`,
      });
      return;
    }
    if (type === 'assistant.reasoning' || type === 'assistant.reasoning_delta') {
      blocks.push({
        id: blockId('thinking', event, order),
        kind: 'thinking',
        order,
        timestamp: event.timestamp,
        text: String(data.content ?? data.deltaContent ?? ''),
        incomplete: type.endsWith('_delta'),
      });
      return;
    }
    if (type === 'assistant.message') {
      const content = assistantContent(data.content);
      const delta = deltas.get(messageKey);
      deltas.delete(messageKey);
      const hasToolRequests = Array.isArray(data.toolRequests) && data.toolRequests.length > 0;
      const reasoningText = typeof data.reasoningText === 'string' ? data.reasoningText : '';
      if (reasoningText) {
        blocks.push({
          id: `thinking:${messageKey}`,
          kind: 'thinking',
          order: delta?.order ?? order,
          timestamp: event.timestamp,
          text: reasoningText,
          incomplete: false,
        });
      }
      if (content.text || delta?.text) {
        blocks.push({
          id: `assistant:${messageKey}`,
          kind: content.delivery || !hasToolRequests ? 'assistant' : 'thinking',
          order: delta?.order ?? order,
          timestamp: event.timestamp,
          text: content.text || delta?.text || '',
          incomplete: false,
        });
      }
      return;
    }
    if (type === 'tool.execution_start') {
      const toolCallId = String(data.toolCallId ?? event.id ?? order);
      const block = {
        id: `tool:${toolCallId}`,
        kind: 'tool' as const,
        order,
        timestamp: event.timestamp,
        toolCallId,
        name: String(data.toolName ?? 'Unknown tool'),
        mcpServerName: typeof data.mcpServerName === 'string' ? data.mcpServerName : undefined,
        input: data.arguments,
        status: 'running' as const,
      };
      tools.set(toolCallId, block);
      blocks.push(block);
      return;
    }
    if (type === 'tool.execution_complete') {
      const toolCallId = String(data.toolCallId ?? event.id ?? order);
      let block = tools.get(toolCallId);
      if (!block) {
        block = {
          id: `tool:${toolCallId}`,
          kind: 'tool',
          order,
          timestamp: event.timestamp,
          toolCallId,
          name: String(data.toolName ?? 'Unknown tool'),
          status: 'partial',
        };
        tools.set(toolCallId, block);
        blocks.push(block);
      }
      block.status = data.success === false ? 'error' : 'completed';
      block.output = resultText(data.result ?? data.output ?? data.content);
      block.error = resultText(data.error);
      return;
    }
    if (type === 'session.compaction_start' || type === 'session.compaction_complete') {
      blocks.push({
        id: blockId('status', event, order),
        kind: 'status',
        order,
        timestamp: event.timestamp,
        label: type === 'session.compaction_start' ? 'Compacting conversation context…' : 'Conversation context compacted',
      });
      return;
    }
    if (type === 'subagent.started' || type === 'subagent.completed' || type === 'subagent.failed') {
      blocks.push({
        id: blockId('status', event, order),
        kind: 'status',
        order,
        timestamp: event.timestamp,
        label: `Custom agent ${type.split('.')[1]}`,
        tone: type.endsWith('failed') ? 'error' : 'muted',
      });
      return;
    }
    if (type === 'session.error' || type === 'model.call_failure') {
      blocks.push({
        id: blockId('status', event, order),
        kind: 'status',
        order,
        timestamp: event.timestamp,
        label: String(data.message ?? data.errorMessage ?? type),
        tone: 'error',
      });
    }
  });

  for (const [key, delta] of deltas) {
    blocks.push({
      id: `assistant:${key}`,
      kind: 'assistant',
      order: delta.order,
      text: delta.text,
      incomplete: true,
    });
  }
  for (const tool of tools.values()) {
    if (tool.status === 'running') tool.status = 'partial';
  }
  return blocks.sort((a, b) => a.order - b.order).map(({ order: _order, ...block }) => block);
}

function parseLines(buffer: Buffer): { events: NativeEvent[]; parseErrors: number } {
  const events: NativeEvent[] = [];
  let parseErrors = 0;
  for (const line of buffer.toString('utf8').split('\n')) {
    if (!line) continue;
    try {
      events.push(JSON.parse(line) as NativeEvent);
    } catch {
      parseErrors += 1;
    }
  }
  return { events, parseErrors };
}

async function completeFileEnd(filePath: string, size: number): Promise<number> {
  if (size === 0) return 0;
  const handle = await open(filePath, 'r');
  try {
    let position = size;
    let first = true;
    while (position > 0) {
      const length = Math.min(position, CHUNK_SIZE);
      const start = position - length;
      const buffer = Buffer.allocUnsafe(length);
      await handle.read(buffer, 0, length, start);
      if (first && buffer[buffer.length - 1] === 0x0a) return size;
      first = false;
      const newline = buffer.lastIndexOf(0x0a);
      if (newline >= 0) return start + newline + 1;
      position = start;
    }
    return 0;
  } finally {
    await handle.close();
  }
}

async function readPreviousTurns(
  filePath: string,
  end: number,
  turns: number,
): Promise<{ buffer: Buffer; start: number }> {
  const handle = await open(filePath, 'r');
  let position = end;
  let buffer = Buffer.alloc(0);
  try {
    while (position > 0 && buffer.length < MAX_PAGE_BYTES) {
      const length = Math.min(CHUNK_SIZE, position);
      const start = position - length;
      const chunk = Buffer.allocUnsafe(length);
      await handle.read(chunk, 0, length, start);
      buffer = Buffer.concat([chunk, buffer]);
      position = start;
      const lines = buffer.toString('utf8').split('\n');
      if (position > 0) lines.shift();
      const matches = lines.reduce((count, line) => {
        try {
          return count + (JSON.parse(line).type === 'user.message' ? 1 : 0);
        } catch {
          return count;
        }
      }, 0);
      if (matches > turns) break;
    }
  } finally {
    await handle.close();
  }
  const lines = buffer.toString('utf8').split(/(?<=\n)/);
  if (position > 0 && lines.length > 0) lines.shift();
  const userIndexes: number[] = [];
  lines.forEach((line, index) => {
    try {
      if (JSON.parse(line).type === 'user.message') userIndexes.push(index);
    } catch {
      // A malformed complete line is counted by parseLines but not a boundary.
    }
  });
  const firstLine = userIndexes.length >= turns ? userIndexes[userIndexes.length - turns] : 0;
  const prefixBytes = Buffer.byteLength(lines.slice(0, firstLine).join(''));
  return {
    buffer: Buffer.from(lines.slice(firstLine).join('')),
    start: position + (position > 0 ? buffer.length - Buffer.byteLength(lines.join('')) : 0) + prefixBytes,
  };
}

export class NativeTranscriptReader {
  private indexes = new Map<string, FileIndex>();

  private async index(filePath: string): Promise<FileIndex> {
    const current = await stat(filePath);
    const cached = this.indexes.get(filePath);
    if (cached && cached.size === current.size && cached.mtimeMs === current.mtimeMs) return cached;
    if (cached && current.size > cached.size) {
      const handle = await open(filePath, 'r');
      let addedEvents = 0;
      try {
        let offset = cached.size;
        const buffer = Buffer.allocUnsafe(CHUNK_SIZE);
        while (offset < current.size) {
          const { bytesRead } = await handle.read(buffer, 0, Math.min(CHUNK_SIZE, current.size - offset), offset);
          for (let i = 0; i < bytesRead; i += 1) if (buffer[i] === 0x0a) addedEvents += 1;
          offset += bytesRead;
        }
      } finally {
        await handle.close();
      }
      const appended = {
        size: current.size,
        mtimeMs: current.mtimeMs,
        completeEnd: await completeFileEnd(filePath, current.size),
        eventCount: cached.eventCount + addedEvents,
      };
      this.indexes.set(filePath, appended);
      return appended;
    }
    let eventCount = 0;
    const handle = await open(filePath, 'r');
    try {
      let offset = 0;
      const buffer = Buffer.allocUnsafe(CHUNK_SIZE);
      while (offset < current.size) {
        const { bytesRead } = await handle.read(buffer, 0, Math.min(CHUNK_SIZE, current.size - offset), offset);
        for (let i = 0; i < bytesRead; i += 1) if (buffer[i] === 0x0a) eventCount += 1;
        offset += bytesRead;
      }
    } finally {
      await handle.close();
    }
    const indexed = {
      size: current.size,
      mtimeMs: current.mtimeMs,
      completeEnd: await completeFileEnd(filePath, current.size),
      eventCount,
    };
    this.indexes.set(filePath, indexed);
    return indexed;
  }

  async read(
    sessionId: string,
    filePath: string,
    options: { cursor?: string; after?: string; turns?: number },
  ): Promise<TranscriptPage> {
    const indexed = await this.index(filePath);
    const turns = Math.min(Math.max(options.turns ?? 6, 1), 20);
    if (options.after) {
      const offset = decodeCursor(options.after, sessionId);
      if (offset > indexed.completeEnd || indexed.completeEnd - offset > MAX_APPEND_BYTES) {
        return {
          availability: 'ready',
          sessionId,
          source: 'events.jsonl',
          totalEvents: indexed.eventCount,
          lastUpdated: indexed.mtimeMs,
          blocks: [],
          beforeCursor: null,
          endCursor: encodeCursor(sessionId, indexed.completeEnd),
          hasMore: false,
          parseErrors: 0,
          resetRequired: true,
        };
      }
      const handle = await open(filePath, 'r');
      try {
        const buffer = Buffer.alloc(indexed.completeEnd - offset);
        await handle.read(buffer, 0, buffer.length, offset);
        const parsed = parseLines(buffer);
        return {
          availability: 'ready',
          sessionId,
          source: 'events.jsonl',
          totalEvents: indexed.eventCount,
          lastUpdated: indexed.mtimeMs,
          blocks: projectNativeEvents(parsed.events),
          beforeCursor: null,
          endCursor: encodeCursor(sessionId, indexed.completeEnd),
          hasMore: false,
          parseErrors: parsed.parseErrors,
        };
      } finally {
        await handle.close();
      }
    }
    const end = options.cursor ? decodeCursor(options.cursor, sessionId) : indexed.completeEnd;
    if (end > indexed.completeEnd) throw new Error('STALE_CURSOR');
    const page = await readPreviousTurns(filePath, end, turns);
    const parsed = parseLines(page.buffer);
    return {
      availability: 'ready',
      sessionId,
      source: 'events.jsonl',
      totalEvents: indexed.eventCount,
      lastUpdated: indexed.mtimeMs,
      blocks: projectNativeEvents(parsed.events),
      beforeCursor: page.start > 0 ? encodeCursor(sessionId, page.start) : null,
      endCursor: encodeCursor(sessionId, end),
      hasMore: page.start > 0,
      parseErrors: parsed.parseErrors,
    };
  }
}
