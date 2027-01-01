// Copyright (c) Microsoft Corporation.
// Licensed under the MIT License.

// Relay-originated "your bot is offline" reply.
//
// The gap this fills: when the owner's laptop agent is disconnected, an inbound
// Teams message is buffered (teams.ts:forwardActivityToLaptop) and delivered the
// instant the laptop reconnects within BUFFER_TTL_MS (drainBufferTo in ws.ts);
// if it never reconnects in that window the message is dropped. Either way the
// sender got no acknowledgement.
//
// This module sends a courtesy reply DIRECTLY from the relay — no laptop needed
// — using the same app-only path outbound.ts uses for laptop sends
// (`adapter.continueConversation` signs the POST with the bot's UAMI creds; the
// laptop is uninvolved).
//
// TRIGGER — the inbound path, the moment an activity is buffered because the bot
// is offline (teams.ts). We reply immediately so the sender isn't left guessing.
// The message itself stays buffered and is auto-delivered on reconnect, so the
// notice tells them we'll "auto-retry for the next N minutes" (= BUFFER_TTL_MS).
// A laptop that reconnects seconds later still answers for real; the notice just
// covers the window where it's genuinely down.
//
// DEDUP — one reply per (bot, conversation) per NOTICE_COOLDOWN_MS, so a burst of
// messages to an offline bot yields a single notice. The in-flight slot is
// reserved synchronously (before the first await) so concurrent sends collapse.

import type { Activity, ConversationReference } from '@microsoft/agents-activity';

import type { TeamsLayer } from './teams.js';
import { getConversationRef, getBotState, state, BUFFER_TTL_MS } from './state.js';
import { ensureRefName } from './refs.js';
import type { BotsRepo } from '../registry/bots-repo.js';
import { log } from '../shared/log.js';
import { splitConversation, truncMsgId } from '../shared/ids.js';
import { trackUsage } from '../shared/telemetry.js';

/** One reply per (bot, conversation) per this window (ms). Absorbs bursts. */
export const NOTICE_COOLDOWN_MS = 120_000;

/**
 * Grace window after a recent disconnect before posting an offline notice.
 * Brief reconnects (e.g. ping timeout / transport close) deliver buffered
 * messages before this elapses, avoiding misleading offline warnings.
 */
export const RECONNECT_GRACE_MS = 15_000;

interface InFlightNotice {
  deliveredWhileInFlight: boolean;
  lostWhileInFlight: boolean;
  covered: Map<string, string | undefined>;
}

interface PendingGraceNotice {
  timer: NodeJS.Timeout;
  requireBuffered: boolean;
  lostDuringGrace: boolean;
}

interface TrackedOfflineNotice {
  messageId: string;
  displayName: string;
  ref: ConversationReference;
  expiresAt: number;
  covered: Map<string, string | undefined>;
  getLayer: () => TeamsLayer;
  repo: BotsRepo;
}

// Dedup and post-delivery tracking are keyed by `${botAppId}:${convId}` — NOT
// conversation alone. Two bots can be installed in the same Teams conversation;
// each offline bot must warn and reconcile independently.
const noticeSentAt = new Map<string, number>();
const inFlight = new Map<string, InFlightNotice>();
const pendingGrace = new Map<string, PendingGraceNotice>();
const activeNotices = new Map<string, TrackedOfflineNotice[]>();

function cooldownKey(botAppId: string, convId: string): string {
  return `${botAppId}:${convId}`;
}

/** Minutes advertised in the notice — derived from the buffer window so copy and
 *  behavior never drift. */
const RETRY_WINDOW_MIN = Math.max(1, Math.round(BUFFER_TTL_MS / 60_000));

/**
 * Build the initial value for the admin-managed offline auto-reply.
 */
export function defaultBotOfflineAutoReply(_env: NodeJS.ProcessEnv = process.env): string {
  return `⚠️ **{{twinName}}** is offline right now, so your message wasn't delivered. We'll auto-retry for the next ${RETRY_WINDOW_MIN} minutes.`;
}

/**
 * Deployment-neutral initial value for the admin-managed offline auto-reply.
 * Exactly one {{twinName}} occurrence is replaced with the bot's configured display name.
 */
export const DEFAULT_BOT_OFFLINE_AUTO_REPLY = defaultBotOfflineAutoReply({});

export function renderOfflineAutoReply(template: string, twinName: string): string {
  return template.replace('{{twinName}}', () => twinName);
}

/** Replacement copy shown once buffered messages for the conversation are confirmed delivered. */
export function formatOfflineNoticeDelivered(twinName: string): string {
  return `✅ **${twinName}** reconnected — your message was delivered.`;
}

interface BufferedMessageShape {
  id?: string;
  type?: string;
  text?: string;
  conversation?: { id?: string };
  attachments?: unknown[];
}

/** True only for an inbound user message that carries content (text or attachment). */
function isUserMessageWithContent(activity: BufferedMessageShape | undefined): boolean {
  if (!activity || activity.type !== 'message') return false;
  const hasText = typeof activity.text === 'string' && activity.text.trim().length > 0;
  const hasAttachment = Array.isArray(activity.attachments) && activity.attachments.length > 0;
  return hasText || hasAttachment;
}

function hasPendingBufferedUserMessages(botAppId: string, convId: string, now: number = Date.now()): boolean {
  const buf = state.buffer.get(botAppId);
  if (!buf || buf.size === 0) return false;
  for (const item of buf.values()) {
    if (!item.offlineBuffered || item.expiresAt <= now) continue;
    const act = item.activity as BufferedMessageShape | undefined;
    if (act?.conversation?.id === convId && isUserMessageWithContent(act)) return true;
  }
  return false;
}

function collectBufferedUserMessages(
  botAppId: string,
  convId: string,
  now: number,
): Map<string, string | undefined> {
  const covered = new Map<string, string | undefined>();
  const buf = state.buffer.get(botAppId);
  if (!buf || buf.size === 0) return covered;
  for (const [deliveryId, item] of buf) {
    if (!item.offlineBuffered || item.expiresAt <= now) continue;
    const act = item.activity as BufferedMessageShape | undefined;
    if (act?.conversation?.id !== convId || !isUserMessageWithContent(act)) continue;
    covered.set(deliveryId, item.id ?? act.id);
  }
  return covered;
}

function markCoveredDelivered(
  covered: Map<string, string | undefined>,
  deliveryId: string | undefined,
  activityId: string | undefined,
): void {
  if (covered.size === 0) return;
  if (deliveryId !== undefined) {
    covered.delete(deliveryId);
    return;
  }
  if (activityId !== undefined) {
    for (const [key, id] of covered) {
      if (id === activityId) covered.delete(key);
    }
  }
}

function resolveBufferedExpiry(
  botAppId: string,
  convId: string,
  now: number,
): number | undefined {
  const buf = state.buffer.get(botAppId);
  if (!buf || buf.size === 0) return undefined;
  let earliest: number | undefined;
  for (const item of buf.values()) {
    if (!item.offlineBuffered || item.expiresAt <= now) continue;
    const act = item.activity as BufferedMessageShape | undefined;
    if (act?.conversation?.id !== convId || !isUserMessageWithContent(act)) continue;
    if (earliest === undefined || item.expiresAt < earliest) earliest = item.expiresAt;
  }
  return earliest;
}

function markBufferedMessagesNotified(botAppId: string, convId: string): void {
  const buf = state.buffer.get(botAppId);
  if (!buf) return;
  for (const item of buf.values()) {
    if (!item.offlineBuffered) continue;
    const act = item.activity as BufferedMessageShape | undefined;
    if (act?.conversation?.id === convId && isUserMessageWithContent(act)) {
      item.notifyOffline = false;
    }
  }
}

export function pruneOfflineNotices(now: number = Date.now()): void {
  for (const [key, ts] of noticeSentAt) {
    if (now - ts >= NOTICE_COOLDOWN_MS) noticeSentAt.delete(key);
  }
  for (const [key, notices] of activeNotices) {
    const live = notices.filter((n) => n.expiresAt > now);
    if (live.length === 0) activeNotices.delete(key);
    else if (live.length !== notices.length) activeNotices.set(key, live);
  }
}

async function updateTrackedNotices(
  botAppId: string,
  convId: string,
  notices: TrackedOfflineNotice[],
): Promise<void> {
  const parts = splitConversation(convId);
  for (const notice of notices) {
    const adapter = notice.getLayer().adapters.get(botAppId);
    if (!adapter) {
      log.warn('[offline-notice] update skipped — no adapter', {
        bot: botAppId.slice(0, 8),
        conv: parts.conv,
        msg: truncMsgId(notice.messageId),
      });
      continue;
    }
    const ref = ensureRefName(getConversationRef(botAppId, convId) ?? notice.ref);
    const displayName = notice.repo.getByBotAppId(botAppId)?.displayName ?? notice.displayName;
    const text = formatOfflineNoticeDelivered(displayName);
    try {
      await adapter.continueConversation(botAppId, ref, async (ctx) => {
        if (typeof ctx.updateActivity !== 'function') {
          throw new Error('adapter context does not support updateActivity');
        }
        await ctx.updateActivity({
          type: 'message',
          id: notice.messageId,
          text,
        } as unknown as Activity);
      });
      log.info('[offline-notice] updated', {
        bot: botAppId.slice(0, 8),
        conv: parts.conv,
        ...(parts.thread ? { channel: parts.channel, thread: parts.thread } : {}),
        msg: truncMsgId(notice.messageId),
      });
      trackUsage('relay_usage', {
        dir: 'out',
        kind: 'offline_notice_delivered',
        bot: botAppId,
        conv: parts.conv,
        channel: parts.channel,
        thread: parts.thread,
        hasCard: '0',
      });
    } catch (err) {
      log.warn('[offline-notice] update_failed', {
        bot: botAppId.slice(0, 8),
        conv: parts.conv,
        msg: truncMsgId(notice.messageId),
        err: (err as Error).message,
      });
    }
  }
}

async function sendOfflineNoticeNow(
  getLayer: () => TeamsLayer,
  repo: BotsRepo,
  botAppId: string,
  convId: string,
  getOfflineAutoReply: () => Promise<string>,
  trackForDelivery: boolean = true,
): Promise<void> {
  if (getBotState(botAppId).socket?.connected) return;

  const key = cooldownKey(botAppId, convId);
  const now = Date.now();
  const last = noticeSentAt.get(key);
  if (last && now - last < NOTICE_COOLDOWN_MS) return;
  if (inFlight.has(key)) return;

  const bot = repo.getByBotAppId(botAppId);
  if (!bot) return;
  const adapter = getLayer().adapters.get(botAppId);
  if (!adapter) return;
  const cachedRef = getConversationRef(botAppId, convId);
  const parts = splitConversation(convId);
  if (!cachedRef) {
    log.warn('[offline-notice] skip — no cached ref', { bot: botAppId.slice(0, 8), conv: parts.conv });
    return;
  }

  const inflightEntry: InFlightNotice = {
    deliveredWhileInFlight: false,
    lostWhileInFlight: !trackForDelivery,
    covered: collectBufferedUserMessages(botAppId, convId, now),
  };
  inFlight.set(key, inflightEntry);
  const ref = ensureRefName(cachedRef);
  const bufferExpiresAt = resolveBufferedExpiry(botAppId, convId, now);
  try {
    // Settings are intentionally fetched only for this exceptional offline
    // path. The store serves a short-lived cross-worker cache; do not log the
    // admin-authored body.
    const text = renderOfflineAutoReply(await getOfflineAutoReply(), bot.displayName);
    const allCoveredDelivered = !inflightEntry.lostWhileInFlight
      && inflightEntry.deliveredWhileInFlight
      && inflightEntry.covered.size === 0
      && !hasPendingBufferedUserMessages(botAppId, convId);
    if (getBotState(botAppId).socket?.connected || allCoveredDelivered) {
      log.info('[offline-notice] skip — bot reconnected mid-send', { bot: botAppId.slice(0, 8), conv: parts.conv });
      return;
    }
    let messageId: string | undefined;
    let reconnected = false;
    await adapter.continueConversation(botAppId, ref, async (ctx) => {
      // Re-check: the laptop may have reconnected between gate 2 and now. If it
      // has, the buffer already drains normally — don't post a stale "offline".
      const deliveredNow = !inflightEntry.lostWhileInFlight
        && inflightEntry.deliveredWhileInFlight
        && inflightEntry.covered.size === 0
        && !hasPendingBufferedUserMessages(botAppId, convId);
      if (getBotState(botAppId).socket?.connected || deliveredNow) {
        reconnected = true;
        return;
      }
      const res = await ctx.sendActivity({ type: 'message', text } as unknown as Activity);
      messageId = (res as { id?: string } | undefined)?.id;
    });
    if (reconnected) {
      log.info('[offline-notice] skip — bot reconnected mid-send', { bot: botAppId.slice(0, 8), conv: parts.conv });
      return;
    }
    if (!messageId) {
      // continueConversation resolved but the SDK's onTurnError swallowed a
      // throw — report, don't pretend success.
      log.warn('[offline-notice] silent_fail', { bot: botAppId.slice(0, 8), conv: parts.conv });
      return;
    }
    const sentAt = Date.now();
    markBufferedMessagesNotified(botAppId, convId);
    log.info('[offline-notice] sent', {
      bot: botAppId.slice(0, 8),
      conv: parts.conv,
      ...(parts.thread ? { channelId: parts.channel, thread: parts.thread } : {}),
      msg: truncMsgId(messageId),
    });
    trackUsage('relay_usage', {
      dir: 'out',
      kind: 'offline_notice',
      bot: botAppId,
      conv: parts.conv,
      channel: parts.channel,
      thread: parts.thread,
    });

    // If any covered message was evicted or expired before/during send, leave
    // the posted notice untouched forever so lost messages are never falsely
    // confirmed as delivered.
    if (inflightEntry.lostWhileInFlight) {
      if (hasPendingBufferedUserMessages(botAppId, convId, sentAt)) {
        noticeSentAt.set(key, sentAt);
      } else {
        noticeSentAt.delete(key);
      }
      return;
    }

    const notice: TrackedOfflineNotice = {
      messageId,
      displayName: bot.displayName,
      ref,
      expiresAt: bufferExpiresAt !== undefined
        ? Math.min(sentAt + BUFFER_TTL_MS, bufferExpiresAt)
        : sentAt + BUFFER_TTL_MS,
      covered: inflightEntry.covered,
      getLayer,
      repo,
    };

    // Delivery may have completed while ctx.sendActivity was awaiting Teams'
    // HTTP response. Reconcile immediately only when every covered item was
    // positively delivered and no buffered messages remain.
    if (inflightEntry.deliveredWhileInFlight
      && notice.covered.size === 0
      && !hasPendingBufferedUserMessages(botAppId, convId, sentAt)) {
      noticeSentAt.delete(key);
      if (inFlight.get(key) === inflightEntry) inFlight.delete(key);
      if (notice.expiresAt > sentAt) {
        await updateTrackedNotices(botAppId, convId, [notice]);
      }
      return;
    }

    // Success — start the cooldown and track the notice for post-delivery reconciliation.
    noticeSentAt.set(key, sentAt);
    const existing = activeNotices.get(key);
    if (existing) existing.push(notice);
    else activeNotices.set(key, [notice]);
  } catch (err) {
    log.warn('[offline-notice] send_failed', {
      bot: botAppId.slice(0, 8),
      conv: parts.conv,
      err: (err as Error).message,
    });
  } finally {
    if (inFlight.get(key) === inflightEntry) inFlight.delete(key);
    pruneOfflineNotices(Date.now());
  }
}

/**
 * Reply to the sender that the bot is offline, if the inbound activity warrants
 * it. When the bot disconnected within RECONNECT_GRACE_MS, defers for the
 * remaining grace window so brief reconnects do not emit misleading offline
 * notices; bots offline longer than the grace window (or never connected since
 * Relay boot) notify immediately. Fire-and-forget: never throws.
 */
export async function notifyOfflineIfMessage(
  getLayer: () => TeamsLayer,
  repo: BotsRepo,
  botAppId: string,
  inboundActivity: unknown,
  getOfflineAutoReply: () => Promise<string> = async () => defaultBotOfflineAutoReply(),
  options?: { graceMs?: number },
): Promise<void> {
  const activity = inboundActivity as BufferedMessageShape | undefined;
  if (!isUserMessageWithContent(activity)) return;

  const convId = activity?.conversation?.id;
  if (!convId) return;

  // Gate 2: only warn while the bot is genuinely still offline.
  const botState = getBotState(botAppId);
  if (botState.socket?.connected) return;

  // Gate 3: per-(bot,conversation) cooldown, in-flight, and pending-grace dedup.
  const key = cooldownKey(botAppId, convId);
  const now = Date.now();
  const last = noticeSentAt.get(key);
  if (last && now - last < NOTICE_COOLDOWN_MS) return;
  if (inFlight.has(key) || pendingGrace.has(key)) return;

  // Gate 4: resolvable bot + adapter + cached ref.
  if (!repo.getByBotAppId(botAppId)) return;
  if (!getLayer().adapters.get(botAppId)) return;
  const parts = splitConversation(convId);
  if (!getConversationRef(botAppId, convId)) {
    log.warn('[offline-notice] skip — no cached ref', { bot: botAppId.slice(0, 8), conv: parts.conv });
    return;
  }

  const graceMs = Math.max(0, options?.graceMs ?? RECONNECT_GRACE_MS);
  const disconnectedAt = botState.disconnectedAt;
  const elapsedSinceDisconnect = disconnectedAt != null ? Math.max(0, now - disconnectedAt) : Infinity;
  const remainingGraceMs = elapsedSinceDisconnect < graceMs ? graceMs - elapsedSinceDisconnect : 0;

  if (remainingGraceMs > 0) {
    const requireBuffered = hasPendingBufferedUserMessages(botAppId, convId, now);
    const timer = setTimeout(() => {
      const current = pendingGrace.get(key);
      if (!current || current.timer !== timer) return;
      pendingGrace.delete(key);
      if (getBotState(botAppId).socket?.connected) return;
      if (current.requireBuffered && !current.lostDuringGrace && !hasPendingBufferedUserMessages(botAppId, convId)) return;
      void sendOfflineNoticeNow(getLayer, repo, botAppId, convId, getOfflineAutoReply, !current.lostDuringGrace);
    }, remainingGraceMs);
    timer.unref();
    pendingGrace.set(key, { timer, requireBuffered, lostDuringGrace: false });
    log.info('[offline-notice] deferred', {
      bot: botAppId.slice(0, 8),
      conv: parts.conv,
      remainingGraceMs,
    });
    return;
  }

  await sendOfflineNoticeNow(getLayer, repo, botAppId, convId, getOfflineAutoReply);
}

/**
 * Invalidate tracked or in-flight offline notices whenever an offline-buffered
 * user message is lost without delivery (buffer-cap eviction or TTL expiry).
 * Guarantees a later delivery in the same conversation cannot falsely mark a
 * notice covering a dropped message as delivered.
 */
export function invalidateOfflineNoticeOnLoss(
  botAppId: string,
  lostActivity: unknown,
  deliveryId?: string,
): void {
  const activity = lostActivity as BufferedMessageShape | undefined;
  if (!isUserMessageWithContent(activity)) return;
  const convId = activity?.conversation?.id;
  if (!convId) return;

  const key = cooldownKey(botAppId, convId);
  const pending = pendingGrace.get(key);
  if (pending) pending.lostDuringGrace = true;

  const inflightEntry = inFlight.get(key);
  if (inflightEntry) inflightEntry.lostWhileInFlight = true;

  if (activeNotices.delete(key)) {
    const parts = splitConversation(convId);
    log.info('[offline-notice] invalidated on buffer loss', {
      bot: botAppId.slice(0, 8),
      conv: parts.conv,
      ...(deliveryId ? { deliveryId: deliveryId.slice(0, 12) } : {}),
    });
  }
}

/**
 * Reconcile pending/posted offline notices once an offline-buffered user message
 * is confirmed delivered (ACKed for activity-ack-v1 clients, or drained for
 * legacy clients). Requires every item covered by a notice to be positively
 * delivered and no remaining unexpired offline-buffered user messages in the
 * conversation. Never called on buffer eviction or expiry.
 */
export async function reconcileOfflineNoticeOnDelivery(
  botAppId: string,
  deliveredActivity: unknown,
  deliveryId?: string,
): Promise<void> {
  const activity = deliveredActivity as BufferedMessageShape | undefined;
  if (!isUserMessageWithContent(activity)) return;
  const convId = activity?.conversation?.id;
  if (!convId) return;

  const key = cooldownKey(botAppId, convId);
  if (!pendingGrace.has(key) && !inFlight.has(key) && !activeNotices.has(key) && !noticeSentAt.has(key)) {
    return;
  }

  const now = Date.now();
  const pending = pendingGrace.get(key);
  const inflightEntry = inFlight.get(key);
  const tracked = activeNotices.get(key);
  if (inflightEntry) markCoveredDelivered(inflightEntry.covered, deliveryId, activity.id);
  if (tracked) {
    for (const notice of tracked) markCoveredDelivered(notice.covered, deliveryId, activity.id);
  }

  if (hasPendingBufferedUserMessages(botAppId, convId, now)) return;

  if (pending) {
    clearTimeout(pending.timer);
    pendingGrace.delete(key);
  }

  if (inflightEntry) {
    inflightEntry.deliveredWhileInFlight = true;
  }

  noticeSentAt.delete(key);

  if (!tracked) return;
  activeNotices.delete(key);

  const valid = tracked.filter((n) => n.expiresAt > now && n.covered.size === 0);
  if (valid.length === 0) return;
  await updateTrackedNotices(botAppId, convId, valid);
}

/** Test-only: clear all dedup, grace-timer, and reconciliation state between cases. */
export function _resetOfflineNoticeCooldown(): void {
  for (const pending of pendingGrace.values()) clearTimeout(pending.timer);
  pendingGrace.clear();
  activeNotices.clear();
  noticeSentAt.clear();
  inFlight.clear();
}
