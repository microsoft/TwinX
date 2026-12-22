// Copyright (c) Microsoft Corporation.
// Licensed under the MIT License.

// Generic owner-scoped in-memory bot state bus & SSE fan-out.
//
// Design:
//   - Relay is intentionally schema-agnostic for bot-reported topics (e.g.
//     'activity', 'metrics', future 'approvals'/'alerts'): it enforces identity
//     binding, topic/size/rate quotas, and prototype-safe JSON validation
//     without coupling Relay releases to client-side payload fields.
//   - Purely in-memory (0 Azure Table reads/writes); ephemeral topics are
//     cleared automatically when a bot disconnects.
//   - Subscribers connect via GET /portal/api/events (1 SSE stream per client
//     per Relay), receive an initial `snapshot` frame, then real-time `state`
//     frames filtered strictly to their own `ownerOid`.
//
// ponytail: single-instance in-memory Map matches Relay's Socket.IO connection
// table; add Pub/Sub fan-out only if Relay scales out beyond 1 instance.

export const BOT_STATE_TOPIC_RE = /^[a-z0-9][a-z0-9._-]{0,31}$/i;
export const BOT_STATE_RESERVED_TOPICS = new Set(['presence']);
export const BOT_STATE_MAX_TOPICS_PER_BOT = 8;
export const BOT_STATE_MAX_BYTES = 100 * 1024;
export const BOT_STATE_MAX_DEPTH = 6;
export const BOT_STATE_RATE_WINDOW_MS = 10_000;
export const BOT_STATE_RATE_MAX_UPDATES = 40;
export const MAX_SSE_SUBSCRIBERS_PER_OWNER = 5;
export const SSE_KEEPALIVE_MS = 25_000;
export const SSE_MAX_QUEUED_BYTES = 512 * 1024;
export const SSE_DRAIN_TIMEOUT_MS = 10_000;

const FORBIDDEN_KEYS = new Set(['__proto__', 'constructor', 'prototype']);

export interface BotTopicEntry {
  data: Record<string, unknown>;
  updatedAt: number;
}

export interface BotPresenceData {
  online: boolean;
  connectedSince: number | null;
  agentVersion: string | null;
  machineName: string | null;
  devBoxUniqueId: string | null;
  devTunnel: {
    status: 'advertised' | 'unavailable';
    url: string | null;
    tunnelId: string | null;
  };
}

export interface BotEventSnapshotEntry {
  botAppId: string;
  displayName: string;
  portalUrl: string;
  presence: BotPresenceData;
  topics: Record<string, BotTopicEntry>;
}

export interface BotEventSnapshot {
  bots: BotEventSnapshotEntry[];
  ts: number;
}

export interface SseResponseLike {
  writableEnded?: boolean;
  destroyed?: boolean;
  writableLength?: number;
  setHeader(name: string, value: string): void;
  flushHeaders?: () => void;
  write(chunk: string): boolean | void;
  end(): void;
  once(event: 'close' | 'error' | 'drain', listener: () => void): unknown;
}

function sanitizeJsonValue(value: unknown, depth: number): unknown {
  if (depth > BOT_STATE_MAX_DEPTH) throw new Error('DEPTH_EXCEEDED');
  if (value === null || typeof value === 'string' || typeof value === 'boolean') return value;
  if (typeof value === 'number') {
    if (!Number.isFinite(value)) throw new Error('NON_FINITE_NUMBER');
    return value;
  }
  if (Array.isArray(value)) {
    const arr: unknown[] = [];
    for (const item of value) {
      arr.push(item === undefined ? null : sanitizeJsonValue(item, depth + 1));
    }
    return arr;
  }
  if (typeof value === 'object' && Object.prototype.toString.call(value) === '[object Object]') {
    const out: Record<string, unknown> = {};
    for (const [key, val] of Object.entries(value as Record<string, unknown>)) {
      if (FORBIDDEN_KEYS.has(key) || val === undefined) continue;
      out[key] = sanitizeJsonValue(val, depth + 1);
    }
    return out;
  }
  throw new Error('UNSUPPORTED_VALUE');
}

export function normalizeBotStateTopic(raw: unknown): string | null {
  if (typeof raw !== 'string') return null;
  const trimmed = raw.trim().toLowerCase();
  if (!BOT_STATE_TOPIC_RE.test(trimmed)) return null;
  return trimmed;
}

export function parseTopicFilterQuery(raw: unknown): Set<string> | null {
  if (typeof raw !== 'string' || !raw.trim()) return null;
  const out = new Set<string>();
  for (const part of raw.split(',')) {
    const topic = normalizeBotStateTopic(part);
    if (topic) out.add(topic);
    if (out.size >= 16) break;
  }
  return out.size > 0 ? out : null;
}

export function sanitizeBotStateData(raw: unknown): Record<string, unknown> | null {
  if (raw === null) return null;
  if (!raw || typeof raw !== 'object' || Array.isArray(raw)) throw new Error('INVALID_DATA');
  const clean = sanitizeJsonValue(raw, 0) as Record<string, unknown>;
  if (Buffer.byteLength(JSON.stringify(clean), 'utf8') > BOT_STATE_MAX_BYTES) {
    throw new Error('PAYLOAD_TOO_LARGE');
  }
  return clean;
}

interface Subscriber {
  res: SseResponseLike;
  topics: Set<string> | null;
  keepaliveTimer: ReturnType<typeof setInterval>;
  expiryTimer?: ReturnType<typeof setTimeout>;
  drainTimer?: ReturnType<typeof setTimeout>;
  draining: boolean;
  backlogBytesSinceDrain: number;
  closed: boolean;
  cleanup: () => void;
}

interface PendingTopicUpdate {
  ownerOid: string;
  data: Record<string, unknown>;
}

function formatSseFrame(event: string, data: unknown): string {
  return `event: ${event}\ndata: ${JSON.stringify(data)}\n\n`;
}

export class BotEventBus {
  private readonly topicsByBot = new Map<string, Map<string, BotTopicEntry>>();
  private readonly subscribersByOwner = new Map<string, Set<Subscriber>>();
  private readonly updateTimestampsByBot = new Map<string, number[]>();
  private readonly pendingByBot = new Map<string, Map<string, PendingTopicUpdate>>();
  private readonly pendingTimersByBot = new Map<string, ReturnType<typeof setTimeout>>();
  private readonly now: () => number;
  private readonly keepaliveMs: number;
  private readonly drainTimeoutMs: number;
  private readonly rateWindowMs: number;

  constructor(opts: {
    now?: () => number;
    keepaliveMs?: number;
    drainTimeoutMs?: number;
    rateWindowMs?: number;
  } = {}) {
    this.now = opts.now ?? (() => Date.now());
    this.keepaliveMs = opts.keepaliveMs ?? SSE_KEEPALIVE_MS;
    this.drainTimeoutMs = opts.drainTimeoutMs ?? SSE_DRAIN_TIMEOUT_MS;
    this.rateWindowMs = opts.rateWindowMs ?? BOT_STATE_RATE_WINDOW_MS;
  }

  private rateLimitWaitMs(botAppId: string, nowMs: number): number {
    const list = this.updateTimestampsByBot.get(botAppId) ?? [];
    const cutoff = nowMs - this.rateWindowMs;
    const recent = list.filter((ts) => ts > cutoff);
    if (recent.length >= BOT_STATE_RATE_MAX_UPDATES) {
      this.updateTimestampsByBot.set(botAppId, recent);
      return Math.max(1, (recent[0] + this.rateWindowMs) - nowMs + 1);
    }
    recent.push(nowMs);
    this.updateTimestampsByBot.set(botAppId, recent);
    return 0;
  }

  private clearPendingBot(botAppId: string): void {
    const timer = this.pendingTimersByBot.get(botAppId);
    if (timer) {
      clearTimeout(timer);
      this.pendingTimersByBot.delete(botAppId);
    }
    this.pendingByBot.delete(botAppId);
  }

  private scheduleTrailingFlush(botAppId: string, delayMs: number): void {
    if (this.pendingTimersByBot.has(botAppId)) return;
    const timer = setTimeout(() => {
      this.pendingTimersByBot.delete(botAppId);
      const queued = this.pendingByBot.get(botAppId);
      if (!queued || queued.size === 0) return;
      for (const [topic, entry] of [...queued.entries()]) {
        const nowMs = this.now();
        const waitMs = this.rateLimitWaitMs(botAppId, nowMs);
        if (waitMs > 0) {
          this.scheduleTrailingFlush(botAppId, waitMs);
          return;
        }
        queued.delete(topic);
        this.applyAndBroadcastTopic(botAppId, entry.ownerOid, topic, entry.data, nowMs);
      }
      if (queued.size === 0) this.pendingByBot.delete(botAppId);
    }, Math.max(1, delayMs));
    timer.unref?.();
    this.pendingTimersByBot.set(botAppId, timer);
  }

  private applyAndBroadcastTopic(
    botAppId: string,
    ownerOid: string,
    topic: string,
    cleanData: Record<string, unknown> | null,
    updatedAt: number,
  ): boolean {
    let botTopics = this.topicsByBot.get(botAppId);
    if (cleanData === null) {
      if (botTopics) {
        botTopics.delete(topic);
        if (botTopics.size === 0) this.topicsByBot.delete(botAppId);
      }
    } else {
      if (!botTopics) {
        botTopics = new Map();
        this.topicsByBot.set(botAppId, botTopics);
      }
      if (!botTopics.has(topic) && botTopics.size >= BOT_STATE_MAX_TOPICS_PER_BOT) return false;
      botTopics.set(topic, { data: cleanData, updatedAt });
    }

    this.broadcast(ownerOid, topic, {
      botAppId,
      topic,
      data: cleanData,
      updatedAt,
    });
    return true;
  }

  setBotTopic(botAppId: string, ownerOid: string, rawTopic: unknown, rawData: unknown): boolean {
    const topic = normalizeBotStateTopic(rawTopic);
    if (!topic || BOT_STATE_RESERVED_TOPICS.has(topic)) return false;

    let cleanData: Record<string, unknown> | null;
    try {
      cleanData = sanitizeBotStateData(rawData);
    } catch {
      return false;
    }

    const updatedAt = this.now();
    // Explicit clears (null) bypass rate limiting and cancel any pending trailing update
    // for that topic so returning to idle takes effect immediately.
    if (cleanData === null) {
      const queued = this.pendingByBot.get(botAppId);
      if (queued) {
        queued.delete(topic);
        if (queued.size === 0) this.clearPendingBot(botAppId);
      }
      return this.applyAndBroadcastTopic(botAppId, ownerOid, topic, null, updatedAt);
    }

    // Check topic-count quota before consuming rate budget or queueing.
    const existingTopics = this.topicsByBot.get(botAppId);
    const existingPending = this.pendingByBot.get(botAppId);
    const knownTopic = existingTopics?.has(topic) || existingPending?.has(topic);
    const distinctTopics = new Set<string>([
      ...(existingTopics ? existingTopics.keys() : []),
      ...(existingPending ? existingPending.keys() : []),
    ]);
    if (!knownTopic && distinctTopics.size >= BOT_STATE_MAX_TOPICS_PER_BOT) return false;

    const waitMs = this.rateLimitWaitMs(botAppId, updatedAt);
    if (waitMs > 0) {
      // Coalesce only the latest state per topic and flush strictly once the rate window opens
      // so the final state after a burst is never silently lost while preserving the 40/10s cap.
      let queued = this.pendingByBot.get(botAppId);
      if (!queued) {
        queued = new Map();
        this.pendingByBot.set(botAppId, queued);
      }
      queued.set(topic, { ownerOid, data: cleanData });
      this.scheduleTrailingFlush(botAppId, waitMs);
      return false;
    }

    // Immediate send supersedes any older pending update for this topic.
    const queued = this.pendingByBot.get(botAppId);
    if (queued) {
      queued.delete(topic);
      if (queued.size === 0) this.clearPendingBot(botAppId);
    }
    return this.applyAndBroadcastTopic(botAppId, ownerOid, topic, cleanData, updatedAt);
  }

  resetBotTopics(botAppId: string): void {
    this.clearPendingBot(botAppId);
    this.topicsByBot.delete(botAppId);
    this.updateTimestampsByBot.delete(botAppId);
  }

  publishPresence(botAppId: string, ownerOid: string, presence: BotPresenceData): void {
    const updatedAt = this.now();
    if (!presence.online) {
      this.clearPendingBot(botAppId);
      this.topicsByBot.delete(botAppId);
      this.updateTimestampsByBot.delete(botAppId);
    }
    this.broadcast(ownerOid, 'presence', {
      botAppId,
      topic: 'presence',
      data: presence,
      updatedAt,
    });
  }

  getBotTopics(botAppId: string, filter?: Set<string> | null): Record<string, BotTopicEntry> {
    const botTopics = this.topicsByBot.get(botAppId);
    if (!botTopics || botTopics.size === 0) return {};
    const out: Record<string, BotTopicEntry> = {};
    for (const [topic, entry] of botTopics.entries()) {
      if (filter && !filter.has(topic)) continue;
      out[topic] = entry;
    }
    return out;
  }

  subscribe(
    ownerOid: string,
    res: SseResponseLike,
    snapshot: BotEventSnapshot,
    opts: { topics?: Set<string> | null; expiresAt?: number } = {},
  ): () => void {
    const key = ownerOid.toLowerCase();
    let set = this.subscribersByOwner.get(key);
    if (!set) {
      set = new Set();
      this.subscribersByOwner.set(key, set);
    }
    // Enforce per-owner cap by evicting the oldest subscriber cleanly.
    while (set.size >= MAX_SSE_SUBSCRIBERS_PER_OWNER) {
      const oldest = set.values().next().value as Subscriber | undefined;
      if (!oldest) break;
      oldest.cleanup();
      try { oldest.res.end(); } catch { /* best-effort */ }
    }

    res.setHeader('Content-Type', 'text/event-stream; charset=utf-8');
    res.setHeader('Cache-Control', 'private, no-cache, no-transform');
    res.setHeader('Connection', 'keep-alive');
    res.setHeader('X-Accel-Buffering', 'no');
    res.flushHeaders?.();

    const sub: Subscriber = {
      res,
      topics: opts.topics ?? null,
      draining: false,
      backlogBytesSinceDrain: 0,
      closed: false,
      keepaliveTimer: setInterval(() => {
        this.writeFrame(sub, ': ping\n\n');
      }, this.keepaliveMs),
      cleanup: () => {
        if (sub.closed) return;
        sub.closed = true;
        clearInterval(sub.keepaliveTimer);
        if (sub.expiryTimer) clearTimeout(sub.expiryTimer);
        if (sub.drainTimer) clearTimeout(sub.drainTimer);
        const ownerSet = this.subscribersByOwner.get(key);
        if (ownerSet) {
          ownerSet.delete(sub);
          if (ownerSet.size === 0) this.subscribersByOwner.delete(key);
        }
      },
    };
    sub.keepaliveTimer.unref?.();

    if (typeof opts.expiresAt === 'number' && Number.isFinite(opts.expiresAt)) {
      const remainingMs = Math.max(0, opts.expiresAt - this.now());
      sub.expiryTimer = setTimeout(() => {
        sub.cleanup();
        try { res.end(); } catch { /* best-effort */ }
      }, remainingMs);
      sub.expiryTimer.unref?.();
    }

    set.add(sub);
    res.once('close', () => sub.cleanup());
    res.once('error', () => sub.cleanup());

    const filteredSnapshot: BotEventSnapshot = opts.topics
      ? {
          ts: snapshot.ts,
          bots: snapshot.bots.map((bot) => {
            const topics: Record<string, BotTopicEntry> = {};
            for (const [k, v] of Object.entries(bot.topics)) {
              if (opts.topics!.has(k)) topics[k] = v;
            }
            return { ...bot, topics };
          }),
        }
      : snapshot;

    this.writeFrame(sub, formatSseFrame('snapshot', filteredSnapshot));

    return () => sub.cleanup();
  }

  private writeFrame(sub: Subscriber, chunk: string): void {
    const { res } = sub;
    if (sub.closed || res.destroyed || res.writableEnded) {
      sub.cleanup();
      return;
    }
    const bytes = Buffer.byteLength(chunk, 'utf8');
    if (sub.draining) {
      if (sub.backlogBytesSinceDrain + bytes > SSE_MAX_QUEUED_BYTES) {
        sub.cleanup();
        try { res.end(); } catch { /* best-effort */ }
        return;
      }
      sub.backlogBytesSinceDrain += bytes;
    }
    try {
      const ok = res.write(chunk);
      if (ok === false) {
        if (!sub.draining) {
          // Allow a single large frame (e.g. multi-bot initial snapshot) to drain normally
          // while bounding both subsequent undrained backlog and total drain duration.
          sub.draining = true;
          sub.backlogBytesSinceDrain = 0;
          sub.drainTimer = setTimeout(() => {
            if (!sub.closed && sub.draining) {
              sub.cleanup();
              try { res.end(); } catch { /* best-effort */ }
            }
          }, this.drainTimeoutMs);
          sub.drainTimer.unref?.();
          res.once('drain', () => {
            sub.draining = false;
            sub.backlogBytesSinceDrain = 0;
            if (sub.drainTimer) {
              clearTimeout(sub.drainTimer);
              sub.drainTimer = undefined;
            }
          });
        }
      } else if (sub.draining) {
        sub.draining = false;
        sub.backlogBytesSinceDrain = 0;
        if (sub.drainTimer) {
          clearTimeout(sub.drainTimer);
          sub.drainTimer = undefined;
        }
      }
    } catch {
      sub.cleanup();
    }
  }

  private broadcast(ownerOid: string, topic: string, payload: unknown): void {
    const set = this.subscribersByOwner.get(ownerOid.toLowerCase());
    if (!set || set.size === 0) return;
    const frame = formatSseFrame('state', payload);
    for (const sub of [...set]) {
      if (sub.topics && !sub.topics.has(topic)) continue;
      this.writeFrame(sub, frame);
    }
  }

  subscriberCount(ownerOid?: string): number {
    if (ownerOid) return this.subscribersByOwner.get(ownerOid.toLowerCase())?.size ?? 0;
    let total = 0;
    for (const set of this.subscribersByOwner.values()) total += set.size;
    return total;
  }

  closeAll(): void {
    for (const timer of this.pendingTimersByBot.values()) clearTimeout(timer);
    this.pendingTimersByBot.clear();
    this.pendingByBot.clear();
    for (const set of [...this.subscribersByOwner.values()]) {
      for (const sub of [...set]) {
        sub.cleanup();
        try { sub.res.end(); } catch { /* best-effort */ }
      }
    }
    this.subscribersByOwner.clear();
  }
}
