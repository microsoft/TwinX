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

/** Official Microsoft Teams Reactions Reference semantic ID for ⌛ ("hold on"),
 *  used while an inbound message is queued behind an active/busy turn. Kept
 *  outside REACTION_CATALOG so `random` never picks it as a normal receipt. */
export const QUEUED_REACTION_TYPE = 'holdon';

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

  /** Milliseconds until at least 1 token is available (0 when available now,
   *  Infinity if the bucket can never accumulate 1 token). */
  msUntilNextToken(now: number = Date.now()): number {
    const elapsedSec = Math.max(0, (now - this.lastRefill) / 1000);
    const current = Math.min(this.capacity, this.tokens + elapsedSec * this.refillPerSec);
    if (current >= 1) return 0;
    if (this.capacity < 1 || this.refillPerSec <= 0) return Number.POSITIVE_INFINITY;
    return Math.max(1, Math.ceil(((1 - current) / this.refillPerSec) * 1000));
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
  op: 'add' | 'remove';
}

/** Normalized target for an inbound message eligible for receipt reactions. */
export interface InboundReactionTarget {
  conversationId: string;
  activityId: string;
  serviceUrl: string;
  tenantId?: string;
  conversationName?: string;
  isChannel: boolean;
  source?: 'teams' | 'peer';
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

export function inboundReactionTargetFromActivity(
  activity: InboundActivityLike | undefined,
): InboundReactionTarget | null {
  if (!isGenuineNewUserMessage(activity)) return null;
  const conversationId = activity!.conversation?.id;
  const serviceUrl = typeof activity!.serviceUrl === 'string' ? activity!.serviceUrl : '';
  const activityId = activity!.id;
  if (!conversationId || !serviceUrl || !activityId) return null;
  const conversationName =
    typeof activity!.conversation?.name === 'string' ? activity!.conversation.name : undefined;
  return {
    conversationId,
    activityId,
    serviceUrl,
    tenantId: activity!.conversation?.tenantId,
    conversationName,
    isChannel: isChannelConversation(activity!),
    source: 'teams',
  };
}

export function inboundReactionTargetFromPeer(
  target: InboundPeerReactionTarget,
): InboundReactionTarget | null {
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
    return null;
  }
  return {
    conversationId,
    activityId,
    serviceUrl: typeof target.serviceUrl === 'string' ? target.serviceUrl : '',
    tenantId: target.tenantId,
    conversationName: target.conversationName,
    isChannel: target.isChannel,
    source: 'peer',
  };
}

async function sendReactionNow(deps: {
  target: InboundReactionTarget;
  op: 'add' | 'remove';
  reactionType: string;
  mode?: ReactionAckMode;
  send: ReactionSender;
  log?: (msg: string, meta?: Record<string, unknown>) => void;
}): Promise<boolean> {
  const { target, op, reactionType, mode, send, log } = deps;
  const sourceMeta = target.source === 'peer' ? { source: 'peer' } : {};
  try {
    const res = await send({
      conversationId: target.conversationId,
      serviceUrl: target.serviceUrl,
      tenantId: target.tenantId,
      conversationName: target.conversationName,
      activityId: target.activityId,
      reactionType,
      op,
    });
    if (res && typeof res === 'object' && 'error' in res && res.error) {
      log?.('[ack] failed (ignored)', {
        code: res.error.code,
        conv: target.conversationId.slice(0, 14),
        op,
        type: reactionType,
        ...sourceMeta,
      });
      return false;
    }
    log?.('[ack] reacted', {
      conv: target.conversationId.slice(0, 14),
      msg: target.activityId.length > 16 ? target.activityId.slice(0, 14) + '..' : target.activityId,
      type: reactionType,
      op,
      isChannel: target.isChannel,
      ...(mode ? { mode } : {}),
      ...sourceMeta,
    });
    return true;
  } catch (err) {
    // Fail silently — an ack must never break inbound handling or the turn.
    log?.('[ack] threw (ignored)', { err: (err as Error).message, op, type: reactionType, ...sourceMeta });
    return false;
  }
}

async function sendReactionOp(deps: {
  target: InboundReactionTarget;
  op: 'add' | 'remove';
  reactionType: string;
  mode?: ReactionAckMode;
  send: ReactionSender;
  limiter: TokenBucket;
  now: () => number;
  log?: (msg: string, meta?: Record<string, unknown>) => void;
}): Promise<boolean> {
  const { target, op, reactionType, limiter, now, log } = deps;
  const sourceMeta = target.source === 'peer' ? { source: 'peer' } : {};
  try {
    if (!limiter.tryTake(now())) {
      log?.('[ack] skipped (rate limit)', {
        conv: target.conversationId.slice(0, 14),
        op,
        type: reactionType,
        ...sourceMeta,
      });
      return false;
    }
    return await sendReactionNow(deps);
  } catch (err) {
    log?.('[ack] threw (ignored)', { err: (err as Error).message, op, type: reactionType, ...sourceMeta });
    return false;
  }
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
    const target = inboundReactionTargetFromActivity(activity);
    if (!target || !modeAllows(config.mode, target.isChannel)) return;
    await sendReactionOp({
      target,
      op: 'add',
      reactionType: pickReactionType(config.emoji, rnd),
      mode: config.mode,
      send,
      limiter,
      now,
      log,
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
    const normalized = inboundReactionTargetFromPeer(target);
    if (!normalized || !modeAllows(config.mode, normalized.isChannel)) return;
    await sendReactionOp({
      target: normalized,
      op: 'add',
      reactionType: pickReactionType(config.emoji, rnd),
      mode: config.mode,
      send,
      limiter,
      now,
      log,
    });
  } catch (err) {
    // Fail silently — an ack must never break inbound Peer handling or the turn.
    log?.('[ack] threw (ignored)', { err: (err as Error).message, source: 'peer' });
  }
}

export interface QueuedReactionEntryInput {
  eventId: string;
  workerConversationId: string;
  target: InboundReactionTarget;
  send: ReactionSender;
  getConfig: () => ReactionAckConfig;
  shouldSuppress?: () => boolean;
}

interface PendingQueuedReaction {
  workerConversationId: string;
  target: InboundReactionTarget;
  send: ReactionSender;
  getConfig: () => ReactionAckConfig;
  shouldSuppress?: () => boolean;
  addPromise: Promise<boolean>;
  canceled: boolean;
}

const MAX_RATE_LIMIT_WAITS = 6;

interface ScheduledTimerEntry {
  handle: ReturnType<typeof setTimeout>;
  cancel: () => void;
}

/**
 * Pure-code reaction state machine for queued inbound messages:
 * - Immediate/steered messages get the normal receipt reaction directly.
 * - Messages queued behind a busy turn get `holdon` (⌛) on enqueue; when
 *   actually dequeued (`onAdmitted`), `holdon` is removed (waiting within the
 *   rate-limit budget without blocking dispatch so ⌛ is never stranded) and
 *   replaced with the normal receipt reaction.
 * - Canceled/cleared/detached messages clean up any applied `holdon` (including
 *   late-completing adds) without adding a normal receipt; `clear()` on
 *   shutdown cancels all timers and drops all state promptly.
 */
export class QueuedReactionTracker {
  private readonly pending = new Map<string, PendingQueuedReaction>();
  private readonly active = new Map<string, PendingQueuedReaction>();
  private readonly activeTimers = new Set<ScheduledTimerEntry>();
  private budgetTail: Promise<void> = Promise.resolve();
  private disposed = false;
  private readonly limiter: TokenBucket;
  private readonly now: () => number;
  private readonly rnd: () => number;
  private readonly scheduleTimer: (fn: () => void, ms: number) => ReturnType<typeof setTimeout>;
  private readonly clearTimer: (handle: ReturnType<typeof setTimeout>) => void;
  private readonly log?: (msg: string, meta?: Record<string, unknown>) => void;

  constructor(opts: {
    limiter?: TokenBucket;
    now?: () => number;
    rnd?: () => number;
    setTimer?: (fn: () => void, ms: number) => ReturnType<typeof setTimeout>;
    clearTimer?: (handle: ReturnType<typeof setTimeout>) => void;
    log?: (msg: string, meta?: Record<string, unknown>) => void;
  } = {}) {
    this.limiter = opts.limiter ?? defaultReactionLimiter;
    this.now = opts.now ?? Date.now;
    this.rnd = opts.rnd ?? Math.random;
    this.scheduleTimer = opts.setTimer ?? ((fn, ms) => setTimeout(fn, ms));
    this.clearTimer = opts.clearTimer ?? ((handle) => clearTimeout(handle));
    this.log = opts.log;
  }

  size(): number {
    return this.pending.size;
  }

  activeCount(): number {
    return this.active.size;
  }

  private waitForTokenDelay(ms: number): Promise<boolean> {
    if (this.disposed) return Promise.resolve(false);
    return new Promise<boolean>((resolve) => {
      let settled = false;
      const done = (ok: boolean) => {
        if (settled) return;
        settled = true;
        this.activeTimers.delete(timerEntry);
        resolve(ok);
      };
      const timerEntry: ScheduledTimerEntry = {
        handle: undefined as unknown as ReturnType<typeof setTimeout>,
        cancel: () => done(false),
      };
      timerEntry.handle = this.scheduleTimer(() => done(!this.disposed), Math.max(1, ms));
      (timerEntry.handle as { unref?: () => void } | undefined)?.unref?.();
      this.activeTimers.add(timerEntry);
    });
  }

  /** Acquire one token from the shared bucket fairly in FIFO order so bulk
   *  cancellations or multi-item drains never stampede and exhaust retries
   *  contending on the same refill. Only token acquisition is serialized —
   *  network sends proceed concurrently once a token is granted. */
  private acquireTokenWithinBudget(shouldAbort: () => boolean): Promise<boolean> {
    const acquired = this.budgetTail.then(async () => {
      for (let attempt = 0; attempt <= MAX_RATE_LIMIT_WAITS; attempt += 1) {
        if (shouldAbort()) return false;
        const currentNow = this.now();
        if (this.limiter.tryTake(currentNow)) return true;
        if (attempt === MAX_RATE_LIMIT_WAITS) break;
        const waitMs = this.limiter.msUntilNextToken(currentNow);
        if (!Number.isFinite(waitMs)) break;
        const ok = await this.waitForTokenDelay(waitMs);
        if (!ok) return false;
      }
      return false;
    });
    this.budgetTail = acquired.then(() => undefined, () => undefined);
    return acquired;
  }

  /** Send a queued-lifecycle reaction op (`remove(holdon)` or follow-up normal
   *  `add`) while honoring the token bucket: if momentarily empty, yield via a
   *  bounded non-blocking FIFO timer until the next token refills rather than
   *  leaving a stale ⌛ indicator behind. */
  private async sendWithinBudget(deps: {
    target: InboundReactionTarget;
    op: 'add' | 'remove';
    reactionType: string;
    mode?: ReactionAckMode;
    send: ReactionSender;
    shouldAbort: () => boolean;
  }): Promise<boolean> {
    const sourceMeta = deps.target.source === 'peer' ? { source: 'peer' } : {};
    const granted = await this.acquireTokenWithinBudget(deps.shouldAbort);
    if (granted) {
      if (deps.shouldAbort()) return false;
      return sendReactionNow({
        target: deps.target,
        op: deps.op,
        reactionType: deps.reactionType,
        mode: deps.mode,
        send: deps.send,
        log: this.log,
      });
    }
    if (!deps.shouldAbort()) {
      this.log?.('[ack] skipped (rate limit)', {
        conv: deps.target.conversationId.slice(0, 14),
        op: deps.op,
        type: deps.reactionType,
        ...sourceMeta,
      });
    }
    return false;
  }

  private cleanupHoldon(eventId: string, entry: PendingQueuedReaction): Promise<void> {
    this.active.set(eventId, entry);
    return (async () => {
      try {
        const holdonAdded = await entry.addPromise;
        if (!holdonAdded || this.disposed || entry.shouldSuppress?.()) return;
        await this.sendWithinBudget({
          target: entry.target,
          op: 'remove',
          reactionType: QUEUED_REACTION_TYPE,
          send: entry.send,
          shouldAbort: () => this.disposed || !!entry.shouldSuppress?.(),
        });
      } catch (err) {
        this.log?.('[ack] threw (ignored)', { err: (err as Error).message });
      } finally {
        if (this.active.get(eventId) === entry) this.active.delete(eventId);
      }
    })();
  }

  async ackImmediate(input: Omit<QueuedReactionEntryInput, 'eventId' | 'workerConversationId'>): Promise<void> {
    if (this.disposed) return;
    try {
      if (input.shouldSuppress?.()) return;
      const config = input.getConfig();
      if (config.mode === 'off' || !modeAllows(config.mode, input.target.isChannel)) return;
      await sendReactionOp({
        target: input.target,
        op: 'add',
        reactionType: pickReactionType(config.emoji, this.rnd),
        mode: config.mode,
        send: input.send,
        limiter: this.limiter,
        now: this.now,
        log: this.log,
      });
    } catch (err) {
      this.log?.('[ack] threw (ignored)', { err: (err as Error).message });
    }
  }

  markQueued(input: QueuedReactionEntryInput): Promise<boolean> {
    if (this.disposed) return Promise.resolve(false);
    try {
      if (input.shouldSuppress?.()) return Promise.resolve(false);
      const config = input.getConfig();
      if (config.mode === 'off' || !modeAllows(config.mode, input.target.isChannel)) {
        return Promise.resolve(false);
      }
      const existing = this.pending.get(input.eventId);
      if (existing) {
        existing.canceled = true;
        this.pending.delete(input.eventId);
      }
      const addPromise = sendReactionOp({
        target: input.target,
        op: 'add',
        reactionType: QUEUED_REACTION_TYPE,
        mode: config.mode,
        send: input.send,
        limiter: this.limiter,
        now: this.now,
        log: this.log,
      });
      this.pending.set(input.eventId, {
        workerConversationId: input.workerConversationId,
        target: input.target,
        send: input.send,
        getConfig: input.getConfig,
        shouldSuppress: input.shouldSuppress,
        addPromise,
        canceled: false,
      });
      return addPromise;
    } catch (err) {
      this.log?.('[ack] threw (ignored)', { err: (err as Error).message });
      return Promise.resolve(false);
    }
  }

  onAdmitted(eventId: string): Promise<void> {
    const entry = this.pending.get(eventId);
    if (!entry) return Promise.resolve();
    this.pending.delete(eventId);
    this.active.set(eventId, entry);
    return (async () => {
      try {
        const holdonAdded = await entry.addPromise;
        if (this.disposed || entry.shouldSuppress?.()) return;
        if (holdonAdded) {
          await this.sendWithinBudget({
            target: entry.target,
            op: 'remove',
            reactionType: QUEUED_REACTION_TYPE,
            send: entry.send,
            shouldAbort: () => this.disposed || !!entry.shouldSuppress?.(),
          });
        }
        if (this.disposed || entry.canceled || entry.shouldSuppress?.()) return;
        const config = entry.getConfig();
        if (config.mode === 'off' || !modeAllows(config.mode, entry.target.isChannel)) return;
        await this.sendWithinBudget({
          target: entry.target,
          op: 'add',
          reactionType: pickReactionType(config.emoji, this.rnd),
          mode: config.mode,
          send: entry.send,
          shouldAbort: () => {
            if (this.disposed || entry.canceled || entry.shouldSuppress?.()) return true;
            const latest = entry.getConfig();
            return latest.mode === 'off' || !modeAllows(latest.mode, entry.target.isChannel);
          },
        });
      } catch (err) {
        this.log?.('[ack] threw (ignored)', { err: (err as Error).message });
      } finally {
        if (this.active.get(eventId) === entry) this.active.delete(eventId);
      }
    })();
  }

  cancel(eventIds: Iterable<string>): Promise<void> {
    const cleanups: Promise<void>[] = [];
    for (const id of eventIds) {
      const activeEntry = this.active.get(id);
      if (activeEntry) activeEntry.canceled = true;
      const entry = this.pending.get(id);
      if (!entry) continue;
      entry.canceled = true;
      this.pending.delete(id);
      cleanups.push(this.cleanupHoldon(id, entry));
    }
    return cleanups.length ? Promise.all(cleanups).then(() => undefined) : Promise.resolve();
  }

  cancelConversation(workerConversationId: string): Promise<void> {
    const cleanups: Promise<void>[] = [];
    for (const entry of this.active.values()) {
      if (entry.workerConversationId === workerConversationId) entry.canceled = true;
    }
    for (const [id, entry] of this.pending) {
      if (entry.workerConversationId !== workerConversationId) continue;
      entry.canceled = true;
      this.pending.delete(id);
      cleanups.push(this.cleanupHoldon(id, entry));
    }
    return cleanups.length ? Promise.all(cleanups).then(() => undefined) : Promise.resolve();
  }

  clear(): void {
    this.disposed = true;
    for (const entry of this.pending.values()) {
      entry.canceled = true;
    }
    for (const entry of this.active.values()) {
      entry.canceled = true;
    }
    this.pending.clear();
    this.active.clear();
    for (const timer of [...this.activeTimers]) {
      this.clearTimer(timer.handle);
      timer.cancel();
    }
    this.activeTimers.clear();
  }
}
