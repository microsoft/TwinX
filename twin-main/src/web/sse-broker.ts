// Copyright (c) Microsoft Corporation.
// Licensed under the MIT License.

// Tiny in-process pub/sub for Server-Sent Events.
//
// Two channels:
//   'events'  — normalized event rows (user/bot/schedule message log)
//   'sdk'     — raw SDK messages (debug panel)
//
// Subscribers filter by conversationId at the handler level.

import type { Response } from 'express';
import { stringifyDiagnostic } from '../diagnostic-redaction.js';

export type SseChannel =
  | 'commands'
  | 'events'
  | 'sdk'
  | 'pending-permissions'
  | 'pending-elicitations'
  | 'subagent-calls'
  | 'subagent-events'
  | 'test-chat-events'
  | 'test-chat-sdk'
  | 'test-chat-subagent-calls'
  | 'test-chat-subagent-events';

export interface SseSubscription {
  channel: SseChannel;
  conversationId: string | null; // null = subscribe to all conversations
  res: Response;
  /** Heartbeat handle so we can stop pinging when this subscriber leaves. */
  heartbeat: NodeJS.Timeout;
}

export interface SsePayload {
  channel: SseChannel;
  conversationId: string;
  /** Free-form payload — JSON-serialized into the SSE `data:` line. */
  data: unknown;
  /** Optional event id for client reconnection (Last-Event-ID). */
  id?: string;
  /** Optional event name (`event:` line); defaults to channel name. */
  type?: string;
}

const HEARTBEAT_INTERVAL_MS = 25_000;

export class SseBroker {
  private subs = new Set<SseSubscription>();

  /**
   * Attach an Express response stream as an SSE subscriber. Returns a
   * teardown function the route handler must call on `req.on('close')`.
   */
  subscribe(res: Response, channel: SseChannel, conversationId: string | null): () => void {
    res.set({
      'Content-Type': 'text/event-stream',
      'Cache-Control': 'no-cache',
      'Connection': 'keep-alive',
      'X-Accel-Buffering': 'no',
    });
    // First byte so the client knows we're alive.
    res.write(': twin-sse open\n\n');

    const heartbeat = setInterval(() => {
      try { res.write(': hb\n\n'); } catch { /* socket might be closed */ }
    }, HEARTBEAT_INTERVAL_MS);
    heartbeat.unref();

    const sub: SseSubscription = { channel, conversationId, res, heartbeat };
    this.subs.add(sub);

    return () => {
      this.subs.delete(sub);
      clearInterval(heartbeat);
      try { res.end(); } catch { /* ignore */ }
    };
  }

  publish(payload: SsePayload): void {
    let wire: string | null = null;
    for (const sub of this.subs) {
      if (sub.channel !== payload.channel) continue;
      if (sub.conversationId !== null && sub.conversationId !== payload.conversationId) continue;
      wire ??= serializeSse(payload);
      try { sub.res.write(wire); } catch { /* peer probably gone — let close handler tidy */ }
    }
  }

  /** For shutdown — disconnect every subscriber gracefully. */
  closeAll(): void {
    for (const sub of this.subs) {
      clearInterval(sub.heartbeat);
      try { sub.res.end(); } catch { /* ignore */ }
    }
    this.subs.clear();
  }

  get subscriberCount(): number {
    return this.subs.size;
  }
}

function serializeSse(payload: SsePayload): string {
  const lines: string[] = [];
  lines.push(`event: ${payload.type ?? payload.channel}`);
  if (payload.id) lines.push(`id: ${payload.id}`);
  // SSE requires each newline in `data` to be a separate `data:` line.
  const diagnostic = ['sdk', 'test-chat-sdk', 'subagent-events', 'test-chat-subagent-events'].includes(payload.channel);
  const data = diagnostic
    ? JSON.stringify(JSON.parse(stringifyDiagnostic({ data: payload.data })).data)
    : JSON.stringify(payload.data);
  for (const dataLine of data.split('\n')) {
    lines.push(`data: ${dataLine}`);
  }
  return `${lines.join('\n')}\n\n`;
}
