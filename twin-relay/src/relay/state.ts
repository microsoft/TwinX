// Copyright (c) Microsoft Corporation.
// Licensed under the MIT License.

// Multi-tenant in-memory state.
//
// Partitioned by **botAppId** (each bot is a distinct connection target — one
// owner can run multiple bots, each with its own laptop agent).
//   - bots:              Map<botAppId, BotState>  - one WS connection per bot
//   - buffer:            Map<botAppId, Map<deliveryId, BufferedActivity>>  - per-bot
//   - conversationRefs:  Map<convId, ConversationReference>        - flat
//
// There is intentionally NO per-conversation "ownership" map. Outbound auth
// is delegated to Teams: `adapter.continueConversation` signs the HTTPS POST
// with the calling bot's AAD credentials, and Teams rejects (403) if that bot
// isn't installed in the conversation. The WS handshake (ws.ts:authorize)
// already binds the calling socket to a specific botAppId, so the relay
// itself doesn't need to gate by conversation.
//
// (Previously a `convBot: Map<convId, botAppId>` field tried to short-circuit
// the Teams round-trip, but it was single-owner and trampled by inbound from
// any second bot installed in the same chat. Removed.)

import type { Socket } from 'socket.io';
import type { ConversationReference } from '@microsoft/agents-activity';
import type { BotProfileSyncPayload, BufferedActivity, CommandPayload } from './types.js';
export type { BotProfileSyncPayload } from './types.js';
import { log } from '../shared/log.js';
import type { PresenceStateRow } from '../registry/backend.js';
import {
  openConversationRefsStore,
  refCacheKey,
  type ConversationRefsStore,
  type LoadedRefs,
} from './refs-store.js';

export interface BotState {
  socket: Socket | null;
  connectedSince: number | null;
  lastConnectedAt?: number | null;
  /** Timestamp of the most recent WS disconnect in this Relay process (null while connected or never connected since boot). */
  disconnectedAt?: number | null;
  ownerOid: string | null;
  ownerUpn: string | null;
  /** twin-main version reported on the WS handshake (null if not reported). */
  agentVersion: string | null;
  /** Owner-client-reported display metadata, never an authorization identity. */
  machineName: string | null;
  /**
   * Capability tokens the agent advertises on the WS handshake (`auth.caps`).
   * Empty for agents that predate capability reporting. Feature-detected by the
   * portal — e.g. `caps.includes('update')` gates the remote "Update" button.
   * Always an array (never null) so callers can `.includes()` unconditionally.
   */
  caps: string[];
  activityStoreId?: string;
  /**
   * Last time we heard from this agent (connect / ping / disconnect), in ms
   * epoch. Survives disconnect so the portal can show "last online" for an
   * agent that's currently offline.
   */
  lastSeenAt: number | null;
}

export interface RelayState {
  /** Connected laptop agents, keyed by botAppId. */
  bots: Map<string, BotState>;

  /** Per-bot inbound activity buffers (BUFFER_TTL_MS window). */
  buffer: Map<string, Map<string, BufferedActivity>>;

  /** Cached references in update order (oldest first), restored from storage on boot. */
  conversationRefs: Map<string, ConversationReference>;

  /** Outbound in-flight count (all bots). */
  outboundInFlight: number;

  startedAt: number;
}

export const state: RelayState = {
  bots: new Map(),
  buffer: new Map(),
  conversationRefs: new Map(),
  outboundInFlight: 0,
  startedAt: Date.now(),
};

let refsStore: ConversationRefsStore | null = null;
const pendingRefWrites = new Map<string, {
  botAppId: string;
  conversationId: string;
  ref: ConversationReference;
}>();

export function getConversationRef(
  botAppId: string,
  conversationId: string,
): ConversationReference | undefined {
  return state.conversationRefs.get(refCacheKey(botAppId, conversationId))
    ?? state.conversationRefs.get(refCacheKey(undefined, conversationId));
}

export async function initializeRefs(): Promise<LoadedRefs> {
  refsStore = await openConversationRefsStore();
  const loaded = await refsStore.load();
  state.conversationRefs = loaded.refs;
  return loaded;
}

export function getBotState(botAppId: string): BotState {
  let s = state.bots.get(botAppId);
  if (!s) {
    s = { socket: null, connectedSince: null, disconnectedAt: null, ownerOid: null, ownerUpn: null, agentVersion: null, machineName: null, caps: [], lastSeenAt: null };
    state.bots.set(botAppId, s);
  }
  return s;
}

export function restoreConnectionHistory(rows: PresenceStateRow[]): void {
  for (const row of rows) {
    if (!row.lastConnectedAt && !row.lastSeenAt) continue;
    const bot = getBotState(row.botAppId);
    if (bot.socket || (bot.lastConnectedAt ?? 0) >= (row.lastConnectedAt ?? 0)) continue;
    bot.lastConnectedAt = row.lastConnectedAt ?? null;
    bot.lastSeenAt = row.lastSeenAt ?? null;
    bot.machineName = row.machineName ?? null;
    bot.agentVersion = row.agentVersion ?? null;
  }
}

/**
 * How long an inbound activity is held in the per-bot buffer while the owner's
 * laptop is offline. Delivery is passive: the buffer is drained the instant the
 * laptop reconnects (drainBufferTo in ws.ts), so this is the max a message waits
 * to be auto-delivered. Was 60s; widened to 10 min so a laptop that comes back
 * within the window still gets the message. Also drives the "auto-retry for the
 * next N minutes" wording in the offline notice.
 */
export const BUFFER_TTL_MS = 600_000;
export const MAX_BUFFERED_ACTIVITIES = 256;

export function getBotBuffer(botAppId: string): Map<string, BufferedActivity> {
  let m = state.buffer.get(botAppId);
  if (!m) {
    m = new Map();
    state.buffer.set(botAppId, m);
  }
  return m;
}

export async function persistRef(
  botAppId: string,
  conversationId: string,
  ref: ConversationReference,
): Promise<void> {
  if (!refsStore) throw new Error('conversation refs store not initialized');
  const key = refCacheKey(botAppId, conversationId);
  state.conversationRefs.delete(key);
  state.conversationRefs.set(key, ref);
  pendingRefWrites.set(key, { botAppId, conversationId, ref });
  await refsStore.upsert(botAppId, conversationId, ref);
  if (pendingRefWrites.get(key)?.ref === ref) pendingRefWrites.delete(key);
}

export async function retryPendingRefs(): Promise<{ attempted: number; failed: number }> {
  const pending = [...pendingRefWrites.values()];
  const results = await Promise.allSettled(
    pending.map(({ botAppId, conversationId, ref }) => persistRef(botAppId, conversationId, ref)),
  );
  return {
    attempted: pending.length,
    failed: results.filter((result) => result.status === 'rejected').length,
  };
}

export function stats() {
  let totalBuffered = 0;
  for (const m of state.buffer.values()) totalBuffered += m.size;
  return {
    connectedBots: [...state.bots.values()].filter((b) => b.socket?.connected).length,
    knownBots: state.bots.size,
    bufferedActivities: totalBuffered,
    cachedRefs: state.conversationRefs.size,
    pendingRefWrites: pendingRefWrites.size,
    outboundInFlight: state.outboundInFlight,
    uptimeSec: Math.round(process.uptime()),
  };
}

/** Snapshot of one bot's WS connection state — for the admin fleet view. */
export interface BotConnectionInfo {
  connected: boolean;
  connectedSince: number | null;
  lastConnectedAt?: number | null;
  ownerUpn: string | null;
  /** Running twin-main version reported by the agent (last known). */
  agentVersion: string | null;
  machineName: string | null;
  /** Capability tokens advertised by the agent (empty for older builds). The
   *  portal feature-detects here — e.g. `caps.includes('update')` gates the
   *  remote Update button. Always an array. */
  caps: string[];
  /** Last time the agent was heard from (ms epoch); survives disconnect. */
  lastSeenAt: number | null;
}

export function getBotConnectionInfo(botAppId: string): BotConnectionInfo {
  const s = state.bots.get(botAppId);
  if (!s) return { connected: false, connectedSince: null, ownerUpn: null, agentVersion: null, machineName: null, caps: [], lastSeenAt: null };
  return {
    connected: !!s.socket?.connected,
    connectedSince: s.connectedSince,
    lastConnectedAt: s.lastConnectedAt ?? null,
    ownerUpn: s.ownerUpn,
    agentVersion: s.agentVersion,
    machineName: s.machineName ?? null,
    caps: s.caps ?? [],
    lastSeenAt: s.lastSeenAt,
  };
}

export function parseReportedMachineName(value: unknown): string | null {
  if (typeof value !== 'string' || value.length > 128 || /[\u0000-\u001f\u007f-\u009f]/.test(value)) return null;
  return value.trim() || null;
}

/**
 * Force-disconnect the laptop agent currently bound to this bot. Emits a
 * `kick` event first so the agent can log a clean shutdown reason, then drops
 * the socket. Returns true if a connection was actually present.
 */
export function kickBot(botAppId: string, reason: string): boolean {
  const s = state.bots.get(botAppId);
  if (!s || !s.socket?.connected) return false;
  if (reason === 'AUTH_POLICY_CHANGED') {
    log.info('[ws] reconnect requested', {
      botAppId,
      reason,
      outcome: 'transport_closed',
    });
    s.socket.conn.close();
    return true;
  }
  try {
    s.socket.emit('kick', { type: 'kick', reason });
  } catch {
    // Ignore — we're about to disconnect anyway.
  }
  s.socket.disconnect(true);
  return true;
}

export function listConnectedBotIds(): string[] {
  const ids: string[] = [];
  for (const [botAppId, botState] of state.bots.entries()) {
    if (botState.socket?.connected) ids.push(botAppId);
  }
  return ids;
}

/**
 * Push updated bot appearance metadata down to the connected laptop agent so
 * its local config, console, system prompt, mentions, and shortcuts stay in sync.
 */
export function pushBotProfile(botAppId: string, profile: BotProfileSyncPayload): boolean {
  const s = state.bots.get(botAppId);
  if (!s || !s.socket?.connected) return false;
  try {
    s.socket.emit('botProfile', profile);
    return true;
  } catch {
    return false;
  }
}

/**
 * Send an out-of-band control `command` DOWN to the laptop agent bound to this
 * bot (portal "Update" button). Returns true only if a live socket received the
 * emit. Fire-and-forget: the agent acks best-effort via `commandResult` then
 * typically restarts, so we don't await delivery. Callers gate on the agent's
 * advertised capability (`getBotConnectionInfo().caps`) BEFORE calling this —
 * an agent that lacks the capability has no listener and would silently drop it.
 */
export function sendBotCommand(botAppId: string, command: 'update'): boolean {
  const s = state.bots.get(botAppId);
  if (!s || !s.socket?.connected) return false;
  const requestId = `cmd-${Date.now().toString(36)}-${Math.random().toString(36).slice(2, 8)}`;
  try {
    s.socket.emit('command', { type: 'command', requestId, command } satisfies CommandPayload);
    return true;
  } catch {
    return false;
  }
}
