// Copyright (c) Microsoft Corporation.
// Licensed under the MIT License.

// Pure-code outbound "reaction acknowledge" for inbound Teams messages.
//
// When a genuine NEW user message arrives, twin-main immediately adds an emoji
// reaction to THAT message as a lightweight ack — independent of and BEFORE the
// LLM/agent turn (no model involved). twin-main owns ALL the policy here (the
// config switch, the emoji catalog, when/what to react, skip rules, rate limit,
// chat-vs-channel gating); the actual connector call executes on the relay,
// because only the relay holds the bot's app-only identity. This module emits a
// generic reaction instruction over the existing laptop→relay op channel
// (RelayClient.reactActivity → relay handleReaction), which performs:
//
//   PUT {serviceUrl}/v3/conversations/{convId}/activities/{activityId}/reactions/{type}
//
// signed with the bot's app-only connector token — the in-process form of the
// verified spike (HTTP 200, app-only capable — no Graph, no delegated perms).
//
// Design guarantees:
//   - Never blocks message handling and NEVER throws — every failure is caught
//     and logged, so an ack failing can't break the inbound turn.
//   - Respects the connector's ~2/sec reaction rate limit via a token bucket;
//     over-budget acks are dropped (not queued) so we never delay handling.
//   - Only fires for real new user messages (type 'message', not the bot's own,
//     not reactions/edits/deletes/system events) so we never ack-loop.

import type { ReactionAckMode } from '../config.js';

// ---------------------------------------------------------------------------
// Curated ACK reaction catalog — THE one place to edit the emoji list.
//
// ONE unified flat list: every entry is BOTH selectable (via the reactionAck
// `emoji` config) AND eligible for `random` (which picks uniformly across the
// whole list). This is the owner's curated 9-emoji ack set — receipts that read
// as "seen / received / got it / on it" (👍 ✅ 👀 👌 🙏 😎 📌 👋 🚀).
//
// `type` is the connector reaction-type string (the {type} path segment). Teams'
// reaction ids come from the GA "Teams Reactions Reference" and are INCONSISTENT
// by design: some are short semantic names (`like`, `ok`, `praying`, `cool`,
// `launch`), others are `<hex-codepoint>_<name>` (e.g. `2705_whiteheavycheckmark`
// for ✅, `1f440_eyes` for 👀). You cannot reliably guess the form — it must be
// looked up (our earlier `1f44c_okhand` / `1f64f_foldedhands` guesses were WRONG;
// the reference lists `ok` and `praying`). Every id here is taken verbatim from
// that reference and confirmed to RENDER in the Teams client via GA
// agent-reactions (connector PUT-200 alone is NOT sufficient — it accepts any
// string but only renders valid reference ids). If a configured emoji is unknown
// the ack falls back to DEFAULT_REACTION_TYPE; any PUT failure is swallowed.
// ---------------------------------------------------------------------------
export interface ReactionCatalogEntry {
  /** Connector reaction-type string sent in the PUT path. */
  type: string;
  /** Display emoji — for docs/logs only; never sent on the wire. */
  emoji: string;
}

export const REACTION_CATALOG: ReactionCatalogEntry[] = [
  { type: 'like', emoji: '👍' }, //                    acknowledged / got it
  { type: '2705_whiteheavycheckmark', emoji: '✅' }, // done / received
  { type: '1f440_eyes', emoji: '👀' }, //              seen / looking
  { type: 'ok', emoji: '👌' }, //                      ok / will do
  { type: 'praying', emoji: '🙏' }, //                 thanks / received
  { type: 'cool', emoji: '😎' }, //                    nice / cool
  { type: '1f4cc_pushpin', emoji: '📌' }, //           noted / pinned
  { type: '1f44b_wavinghand', emoji: '👋' }, //        hello / got it
  { type: 'launch', emoji: '🚀' }, //                  on it / shipping
];

/** Safe default reaction type — used when a configured specific emoji is
 *  unknown. Itself a live-verified catalog member. */
export const DEFAULT_REACTION_TYPE = 'like';

/** The value that selects a random reaction on each ack. */
export const RANDOM_EMOJI = 'random';

export function isKnownReactionType(type: string): boolean {
  return REACTION_CATALOG.some((e) => e.type === type);
}

/**
 * Resolve the configured emoji setting to a concrete connector reaction-type.
 *   - 'random'                -> a random entry from the WHOLE catalog
 *   - a known catalog type    -> that type
 *   - anything else (typo)    -> DEFAULT_REACTION_TYPE
 * `rnd` is injectable for deterministic tests.
 */
export function pickReactionType(emojiSetting: string, rnd: () => number = Math.random): string {
  const setting = (emojiSetting ?? '').trim();
  if (setting.toLowerCase() === RANDOM_EMOJI) {
    // Unified list: random picks uniformly across the entire catalog (every
    // entry is a live-verified ack reaction).
    const idx = Math.min(REACTION_CATALOG.length - 1, Math.floor(rnd() * REACTION_CATALOG.length));
    const choice = REACTION_CATALOG[idx];
    return choice ? choice.type : DEFAULT_REACTION_TYPE;
  }
  return isKnownReactionType(setting) ? setting : DEFAULT_REACTION_TYPE;
}

// ---------------------------------------------------------------------------
// Rate limiter — token bucket, max 2 tokens, refills at 2 tokens/sec, to honor
// the connector's ~2 reactions/sec limit. Over-budget acks are dropped so we
// never delay inbound handling. `now` is injectable for deterministic tests.
// ---------------------------------------------------------------------------
export class TokenBucket {
  private tokens: number;
  private lastRefill: number;

  constructor(
    private readonly capacity = 2,
    private readonly refillPerSec = 2,
    now: number = Date.now(),
  ) {
    this.tokens = capacity;
    this.lastRefill = now;
  }

  tryTake(now: number = Date.now()): boolean {
    const elapsedSec = Math.max(0, (now - this.lastRefill) / 1000);
    if (elapsedSec > 0) {
      this.tokens = Math.min(this.capacity, this.tokens + elapsedSec * this.refillPerSec);
      this.lastRefill = now;
    }
    if (this.tokens >= 1) {
      this.tokens -= 1;
      return true;
    }
    return false;
  }
}

/** Process-wide limiter shared across all conversations (the connector's
 *  reaction rate limit is per-bot, so a single bucket is correct). */
export const defaultReactionLimiter = new TokenBucket();

// ---------------------------------------------------------------------------
// Skip rules + chat/channel gating.
// ---------------------------------------------------------------------------
export interface InboundActivityLike {
  type?: string;
  id?: string;
  text?: string;
  value?: unknown;
  conversation?: { id?: string; conversationType?: string; tenantId?: string; name?: string };
  channelData?: unknown;
  serviceUrl?: string;
  from?: { id?: string; role?: string };
  recipient?: { id?: string };
}

/** True when this is a genuine NEW user message worth acking. Excludes
 *  reactions / edits / deletes / typing / conversationUpdate (non-'message'
 *  types), messages with no id to react to, Adaptive Card Action.Submit
 *  callbacks (synthetic `f:...` ids or value-only submits), and anything the
 *  bot itself authored (by role or by from===recipient) so we never ack-loop. */
export function isGenuineNewUserMessage(activity: InboundActivityLike | undefined): boolean {
  if (!activity) return false;
  if (activity.type !== 'message') return false;
  if (!activity.id) return false;
  if (activity.id.startsWith('f:')) return false;
  if (activity.value && typeof activity.value === 'object' && !activity.text?.trim()) return false;
  const from = activity.from;
  if (from?.role === 'bot') return false;
  const recipientId = activity.recipient?.id;
  if (from?.id && recipientId && from.id === recipientId) return false;
  return true;
}

/** Detect a Teams channel (vs a 1:1 / group chat). */
export function isChannelConversation(activity: InboundActivityLike): boolean {
  const convType = activity.conversation?.conversationType;
  if (convType === 'channel') return true;
  // Fallback: channel activities carry channelData.team / channelData.channel.
  const cd = activity.channelData as { team?: unknown; channel?: unknown } | undefined;
  return Boolean(cd && (cd.team || cd.channel));
}

/** True when the configured mode permits acking this conversation type. */
export function modeAllows(mode: ReactionAckMode, isChannel: boolean): boolean {
  switch (mode) {
    case 'off':
      return false;
    case 'always':
      return true;
    case 'chat':
      return !isChannel;
    case 'channel':
      return isChannel;
    default:
      return true; // unknown → treat as 'always' (config already normalizes this)
  }
}

// ---------------------------------------------------------------------------
// The ack entrypoint.
// ---------------------------------------------------------------------------
export interface ReactionAckConfig {
  mode: ReactionAckMode;
  emoji: string;
}

/** The instruction handed to the relay to perform the connector reaction. */
export interface ReactionInstruction {
  conversationId: string;
  serviceUrl: string;
  tenantId?: string;
  conversationName?: string;
  activityId: string;
  reactionType: string;
  op: 'add';
}

/** Sends the reaction instruction to the relay. Returns the op result (or void).
 *  Injected so this module is testable without a live socket. */
export type ReactionSender = (
  instr: ReactionInstruction,
) => Promise<{ error?: { code: string; message: string } } | void>;

export interface MaybeAckDeps {
  activity: InboundActivityLike | undefined;
  config: ReactionAckConfig;
  send: ReactionSender;
  limiter: TokenBucket;
  now?: () => number;
  rnd?: () => number;
  log?: (msg: string, meta?: Record<string, unknown>) => void;
}

/**
 * Add an emoji reaction to a brand-new inbound Teams user message, if the
 * config + message qualify. Pure code — NEVER throws (fire-and-forget from the
 * caller). Call it BEFORE the LLM/agent turn so the ack lands ahead of any
 * reply, and do NOT await it on the turn path.
 */
export async function maybeAckInboundMessage(deps: MaybeAckDeps): Promise<void> {
  const { activity, config, send, limiter } = deps;
  const now = deps.now ?? Date.now;
  const rnd = deps.rnd ?? Math.random;
  const log = deps.log;
  try {
    if (config.mode === 'off') return;
    if (!isGenuineNewUserMessage(activity)) return;
    const isChannel = isChannelConversation(activity!);
    if (!modeAllows(config.mode, isChannel)) return;

    const conversationId = activity!.conversation?.id;
    const serviceUrl = typeof activity!.serviceUrl === 'string' ? activity!.serviceUrl : '';
    const activityId = activity!.id;
    if (!conversationId || !serviceUrl || !activityId) return;

    if (!limiter.tryTake(now())) {
      log?.('[ack] skipped (rate limit)', { conv: conversationId.slice(0, 14) });
      return;
    }

    const reactionType = pickReactionType(config.emoji, rnd);
    const conversationName =
      typeof activity!.conversation?.name === 'string' ? activity!.conversation.name : undefined;
    const res = await send({
      conversationId,
      serviceUrl,
      tenantId: activity!.conversation?.tenantId,
      conversationName,
      activityId,
      reactionType,
      op: 'add',
    });
    if (res && typeof res === 'object' && 'error' in res && res.error) {
      log?.('[ack] failed (ignored)', { code: res.error.code, conv: conversationId.slice(0, 14) });
      return;
    }
    log?.('[ack] reacted', {
      conv: conversationId.slice(0, 14),
      msg: activityId.length > 16 ? activityId.slice(0, 14) + '..' : activityId,
      type: reactionType,
      isChannel,
      mode: config.mode,
    });
  } catch (err) {
    // Fail silently — an ack must never break inbound handling or the turn.
    log?.('[ack] threw (ignored)', { err: (err as Error).message });
  }
}

export interface InboundPeerReactionTarget {
  conversationId: string;
  teamsMessageId?: string;
  serviceUrl?: string;
  tenantId?: string;
  conversationName?: string;
  isChannel: boolean;
}

export interface MaybeAckPeerDeps {
  target: InboundPeerReactionTarget;
  config: ReactionAckConfig;
  send: ReactionSender;
  limiter: TokenBucket;
  now?: () => number;
  rnd?: () => number;
  log?: (msg: string, meta?: Record<string, unknown>) => void;
}

/**
 * Add an emoji reaction to a brand-new inbound Peer message when a confirmed
 * native Teams post ID (`teamsMessageId`) is present. Mirrors
 * `maybeAckInboundMessage` (same mode/emoji/limiter/silent-failure contract).
 */
export async function maybeAckInboundPeerMessage(deps: MaybeAckPeerDeps): Promise<void> {
  const { target, config, send, limiter } = deps;
  const now = deps.now ?? Date.now;
  const rnd = deps.rnd ?? Math.random;
  const log = deps.log;
  try {
    if (config.mode === 'off') return;
    const conversationId = target.conversationId;
    const activityId = target.teamsMessageId;
    if (
      !conversationId
      || typeof activityId !== 'string'
      || !activityId
      || activityId.length > 512
      || /[\s\u0000-\u001f\u007f]/.test(activityId)
      || activityId.startsWith('f:')
    ) {
      return;
    }
    if (!modeAllows(config.mode, target.isChannel)) return;

    if (!limiter.tryTake(now())) {
      log?.('[ack] skipped (rate limit)', { conv: conversationId.slice(0, 14), source: 'peer' });
      return;
    }

    const reactionType = pickReactionType(config.emoji, rnd);
    const res = await send({
      conversationId,
      serviceUrl: typeof target.serviceUrl === 'string' ? target.serviceUrl : '',
      tenantId: target.tenantId,
      conversationName: target.conversationName,
      activityId,
      reactionType,
      op: 'add',
    });
    if (res && typeof res === 'object' && 'error' in res && res.error) {
      log?.('[ack] failed (ignored)', { code: res.error.code, conv: conversationId.slice(0, 14), source: 'peer' });
      return;
    }
    log?.('[ack] reacted', {
      conv: conversationId.slice(0, 14),
      msg: activityId.length > 16 ? activityId.slice(0, 14) + '..' : activityId,
      type: reactionType,
      isChannel: target.isChannel,
      mode: config.mode,
      source: 'peer',
    });
  } catch (err) {
    // Fail silently — an ack must never break inbound Peer handling or the turn.
    log?.('[ack] threw (ignored)', { err: (err as Error).message, source: 'peer' });
  }
}
