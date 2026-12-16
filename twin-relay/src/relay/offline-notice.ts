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

import type { Activity } from '@microsoft/agents-activity';

import type { TeamsLayer } from './teams.js';
import { getConversationRef, getBotState, BUFFER_TTL_MS } from './state.js';
import { ensureRefName } from './refs.js';
import type { BotsRepo } from '../registry/bots-repo.js';
import { log } from '../shared/log.js';
import { splitConversation, truncMsgId } from '../shared/ids.js';
import { trackUsage } from '../shared/telemetry.js';
import { resolvePortalShortlink } from '../shared/instance-config.js';

/** One reply per (bot, conversation) per this window (ms). Absorbs bursts. */
export const NOTICE_COOLDOWN_MS = 120_000;

// Dedup is keyed by `${botAppId}:${convId}` — NOT conversation alone. Two bots
// can be installed in the same Teams conversation (e.g. a group chat with two
// people's Twins); each offline bot must be able to warn about itself, so a
// conversation-only key would wrongly suppress the second bot's notice.
//
// Two structures on purpose:
//   - `noticeSentAt`: last SUCCESSFUL send per key — drives the cooldown. Only
//     written after Teams confirms, so a failed/skipped attempt doesn't blackhole
//     the key for the cooldown window (a later message retries).
//   - `inFlight`: keys with a send in progress — reserved synchronously before
//     the first await so a burst of same-key messages collapses to a single send.
const noticeSentAt = new Map<string, number>();
const inFlight = new Set<string>();

function cooldownKey(botAppId: string, convId: string): string {
  return `${botAppId}:${convId}`;
}

/** Minutes advertised in the notice — derived from the buffer window so copy and
 *  behavior never drift. */
const RETRY_WINDOW_MIN = Math.max(1, Math.round(BUFFER_TTL_MS / 60_000));

/**
 * Build the initial value for the admin-managed offline auto-reply.
 * Includes the configured portal short link footer only when TWIN_PORTAL_SHORTLINK is set.
 */
export function defaultBotOfflineAutoReply(env: NodeJS.ProcessEnv = process.env): string {
  const base = `⚠️ **{{twinName}}** is offline right now, so your message wasn't delivered. We'll auto-retry for the next ${RETRY_WINDOW_MIN} minutes.`;
  const shortlink = resolvePortalShortlink(env)?.replace(/\/$/, '');
  if (!shortlink) return base;
  const label = shortlink.replace(/^https?:\/\//, '');
  return [
    base,
    '',
    '---',
    '',
    `Powered by ⚡ [${label}](${shortlink})`,
  ].join('\n');
}

/**
 * Deployment-neutral initial value for the admin-managed offline auto-reply.
 * Exactly one {{twinName}} occurrence is replaced with the bot's configured display name.
 */
export const DEFAULT_BOT_OFFLINE_AUTO_REPLY = defaultBotOfflineAutoReply({});

export function renderOfflineAutoReply(template: string, twinName: string): string {
  return template.replace('{{twinName}}', () => twinName);
}

interface BufferedMessageShape {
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

function pruneCooldown(now: number): void {
  for (const [key, ts] of noticeSentAt) {
    if (now - ts >= NOTICE_COOLDOWN_MS) noticeSentAt.delete(key);
  }
}

/**
 * Reply to the sender that the bot is offline, if the inbound activity warrants
 * it. Called from the inbound path the moment an activity is buffered because the
 * laptop is offline. Fire-and-forget: never throws (all failures are logged).
 * Gates:
 *   1. activity is a user message with content (skip conversationUpdate/typing/…)
 *   2. the bot is STILL offline — checked here AND re-checked just before the
 *      send, so a laptop that reconnects mid-send doesn't get a stale "offline"
 *   3. not within the per-(bot,conversation) cooldown, and no send already in
 *      flight for that key (burst dedup)
 *   4. a bot + adapter + cached ConversationReference are all resolvable
 * The cooldown starts only after Teams confirms the send, so a failed/skipped
 * attempt leaves a later message free to retry.
 */
export async function notifyOfflineIfMessage(
  getLayer: () => TeamsLayer,
  repo: BotsRepo,
  botAppId: string,
  inboundActivity: unknown,
  getOfflineAutoReply: () => Promise<string> = async () => defaultBotOfflineAutoReply(),
): Promise<void> {
  const activity = inboundActivity as BufferedMessageShape | undefined;
  if (!isUserMessageWithContent(activity)) return;

  const convId = activity?.conversation?.id;
  if (!convId) return;

  // Gate 2: only warn while the bot is genuinely still offline.
  if (getBotState(botAppId).socket?.connected) return;

  // Gate 3: per-(bot,conversation) cooldown + in-flight guard. Both are read and
  // the in-flight slot is reserved synchronously (before any await) so a burst of
  // same-key messages collapses to a single send.
  const key = cooldownKey(botAppId, convId);
  const now = Date.now();
  const last = noticeSentAt.get(key);
  if (last && now - last < NOTICE_COOLDOWN_MS) return;
  if (inFlight.has(key)) return;

  // Gate 4: resolvable bot + adapter + cached ref.
  const bot = repo.getByBotAppId(botAppId);
  if (!bot) return;
  const adapter = getLayer().adapters.get(botAppId);
  if (!adapter) return;
  const cachedRef = getConversationRef(botAppId, convId);
  const parts = splitConversation(convId);
  if (!cachedRef) {
    // Cache is cold (e.g. relay restarted). Without a ref we can't address the
    // conversation — skip rather than risk a malformed send.
    log.warn('[offline-notice] skip — no cached ref', { bot: botAppId.slice(0, 8), conv: parts.conv });
    return;
  }

  inFlight.add(key);
  const ref = ensureRefName(cachedRef);
  try {
    // Settings are intentionally fetched only for this exceptional offline
    // path. The store serves a short-lived cross-worker cache; do not log the
    // admin-authored body.
    const text = renderOfflineAutoReply(await getOfflineAutoReply(), bot.displayName);
    let messageId: string | undefined;
    let reconnected = false;
    await adapter.continueConversation(botAppId, ref, async (ctx) => {
      // Re-check: the laptop may have reconnected between gate 2 and now. If it
      // has, the buffer already drains normally — don't post a stale "offline".
      if (getBotState(botAppId).socket?.connected) {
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
      // throw (see teams-delivery landmine #4) — report, don't pretend success.
      log.warn('[offline-notice] silent_fail', { bot: botAppId.slice(0, 8), conv: parts.conv });
      return;
    }
    // Success — start the cooldown only now.
    noticeSentAt.set(key, Date.now());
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
  } catch (err) {
    log.warn('[offline-notice] send_failed', {
      bot: botAppId.slice(0, 8),
      conv: parts.conv,
      err: (err as Error).message,
    });
  } finally {
    inFlight.delete(key);
    pruneCooldown(now);
  }
}

/** Test-only: clear the dedup state between cases. */
export function _resetOfflineNoticeCooldown(): void {
  noticeSentAt.clear();
  inFlight.clear();
}
