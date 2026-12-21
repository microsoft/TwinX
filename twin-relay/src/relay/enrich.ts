// Copyright (c) Microsoft Corporation.
// Licensed under the MIT License.

// Inbound activity enrichment (issue #54).
//
// twin-main has no Bot Framework dependency — it only sees the forwarded
// activity JSON. Two things it therefore can't do on its own, and which we do
// here (relay-side) where the bot identity + ConnectorClient live:
//
//   (A) Image download token. Teams attachment `contentUrl`s
//       (smba.trafficmanager.net/.../v3/attachments/<id>/views/original) need a
//       Bot Framework connector bearer token. We DON'T download the bytes here
//       (that would mean shipping multi-MB blobs over the WS); instead we mint a
//       short-lived connector token and hand it to the laptop, which downloads
//       the image itself. The token is returned to the caller and rides on the
//       forwarded payload OUTSIDE `activity` (so it never lands in the laptop's
//       durable inbound-payload log).
//
//   (B) Mention identity. A mention entity's `mentioned.id` is a Teams MRI
//       (`29:…` / `8:orgid:…`), not an AAD object id. We resolve each via
//       getConversationMember and stamp the real `aadObjectId` back onto the
//       entity in place (additive — the MRI is left untouched).
//       Bot mentions (`28:...`) stay intact without a user-member lookup.
//
// Everything here is best-effort: a failure must never break the forward path
// or the user's turn. We log and move on.

import type { Activity } from '@microsoft/agents-activity';
import { MsalTokenProvider, type AuthConfiguration, type AuthProvider } from '@microsoft/agents-hosting';
import type { ConnectorClient } from '@microsoft/agents-hosting';
import { log } from '../shared/log.js';
import { splitConversation, truncMsgId } from '../shared/ids.js';

/** Bot Framework connector resource. A `.default` token for this audience is
 *  what the attachment endpoints (smba.trafficmanager.net) accept. */
const CONNECTOR_SCOPE = 'https://api.botframework.com/.default';

import type { AttachmentToken } from './types.js';
export type { AttachmentToken } from './types.js';

export interface EnrichResult {
  /** Present only when the activity carries downloadable image attachment(s). */
  attachmentToken?: AttachmentToken;
}

/**
 * Enrich an inbound activity in place (mentions) and mint an image-download
 * token when needed. Best-effort; never throws.
 */
export async function enrichInboundActivity(
  activity: Activity,
  connector: ConnectorClient | undefined,
  authConfig: AuthConfiguration,
  tokenProvider?: AuthProvider,
): Promise<EnrichResult> {
  const result: EnrichResult = {};

  // conversationUpdate: resolve `activity.from` (the user who added the bot) to
  // a real AAD object id + display name so the laptop can tell WHO added the bot
  // (owner vs non-owner) and show a name in the console. No attachment token
  // here — image handling stays message-only. Best-effort; never throws.
  if (activity?.type === 'conversationUpdate') {
    try {
      await resolveActivityFrom(activity, connector);
    } catch (err) {
      log.warn('[enrich] conversationUpdate from resolution failed', { err: (err as Error).message });
    }
    return result;
  }

  if (activity?.type !== 'message') return result;

  // Diagnostic snapshot of what we received (issue #54 live test). Logs shapes,
  // never bytes/tokens. Keep until the relay-enrichment round-trip is confirmed.
  const atts = Array.isArray(activity.attachments) ? (activity.attachments as RawAttachment[]) : [];
  const ents = Array.isArray(activity.entities) ? (activity.entities as { type?: string }[]) : [];
  const convParts = splitConversation(activity.conversation?.id);
  const convType =
    (activity.conversation as { conversationType?: string } | undefined)?.conversationType ?? 'unknown';
  log.info('[enrich] inbound', {
    conv: convParts.conv,
    ...(convParts.thread ? { channelId: convParts.channel, thread: convParts.thread } : {}),
    convType,
    msg: truncMsgId(activity.id),
    hasConnector: Boolean(connector),
    attachments: atts.length,
    attTypes: atts.map((a) => a?.contentType ?? '?').slice(0, 8),
    mentions: ents.filter((e) => e?.type === 'mention').length,
    entityTypes: Array.from(new Set(ents.map((e) => e?.type ?? '?'))).slice(0, 8),
  });

  try {
    await resolveMentions(activity, connector);
  } catch (err) {
    log.warn('[enrich] mention resolution failed', { err: (err as Error).message });
  }

  try {
    const downloadable = hasDownloadableImage(activity);
    log.info('[enrich] image-token decision', { downloadable, attachments: atts.length });
    if (downloadable) {
      const token = await mintConnectorToken(authConfig, tokenProvider);
      if (token) {
        result.attachmentToken = token;
        log.info('[enrich] connector token minted', {
          len: token.token.length,
          expiresAt: token.expiresAt ?? 'unknown',
        });
      } else {
        log.warn('[enrich] connector token mint returned empty');
      }
    }
  } catch (err) {
    log.warn('[enrich] token mint failed', { err: (err as Error).message });
  }

  return result;
}

// ── (B) mentions ────────────────────────────────────────────────────────────

interface MentionEntity {
  type?: string;
  mentioned?: { id?: string; name?: string; aadObjectId?: string };
}

async function resolveMentions(activity: Activity, connector: ConnectorClient | undefined): Promise<void> {
  const convId = activity.conversation?.id;
  if (!connector || !convId) return;
  const entities = Array.isArray(activity.entities) ? (activity.entities as MentionEntity[]) : [];
  const mentions = entities.filter((e) => e?.type === 'mention' && e.mentioned?.id && !e.mentioned.aadObjectId);
  if (mentions.length === 0) return;

  // De-dupe by MRI — the same person is often mentioned once but be defensive.
  const byMri = new Map<string, MentionEntity[]>();
  for (const m of mentions) {
    const mri = m.mentioned!.id!;
    if (/^28:/i.test(mri)) continue;
    const arr = byMri.get(mri) ?? [];
    arr.push(m);
    byMri.set(mri, arr);
  }

  let resolved = 0;
  for (const [mri, ents] of byMri) {
    try {
      const member = await connector.getConversationMember(mri, convId);
      const aad = (member as { aadObjectId?: string } | undefined)?.aadObjectId;
      if (aad) {
        for (const e of ents) e.mentioned!.aadObjectId = aad;
        resolved++;
      }
    } catch (err) {
      log.warn('[enrich] getConversationMember failed', {
        conv: convId.slice(0, 14),
        err: (err as Error).message,
      });
    }
  }
  if (resolved > 0) {
    log.info('[enrich] mentions resolved', { conv: convId.slice(0, 14), resolved, total: byMri.size });
  }
}

// ── conversationUpdate: resolve `from` to a real AAD oid + name ───────────────

interface FromAccount {
  id?: string;
  name?: string;
  aadObjectId?: string;
}

/**
 * Resolve `activity.from` (the user who added the bot, on a conversationUpdate)
 * to a real AAD object id + display name and stamp them back in place
 * (additive — the MRI `from.id` is left untouched). conversationUpdate is NOT
 * enriched on the `message` path, and its `from` frequently lacks both the oid
 * (needed to compare the adder to the owner) and the name (shown in the console
 * "Added by" column), so we resolve it the same way resolveMentions does for
 * mention entities. Best-effort; per-call try/catch so a connector hiccup never
 * breaks the forward path.
 */
async function resolveActivityFrom(activity: Activity, connector: ConnectorClient | undefined): Promise<void> {
  const convId = activity.conversation?.id;
  const from = (activity as { from?: FromAccount }).from;
  if (!connector || !convId || !from?.id) return;
  // Already complete — nothing to resolve.
  if (from.aadObjectId && from.name) return;
  try {
    const member = await connector.getConversationMember(from.id, convId);
    const m = member as { aadObjectId?: string; name?: string } | undefined;
    let stamped = false;
    if (!from.aadObjectId && m?.aadObjectId) {
      from.aadObjectId = m.aadObjectId;
      stamped = true;
    }
    if (!from.name && m?.name) {
      from.name = m.name;
      stamped = true;
    }
    if (stamped) {
      log.info('[enrich] conversationUpdate from resolved', {
        conv: convId.slice(0, 14),
        hasOid: Boolean(from.aadObjectId),
        hasName: Boolean(from.name),
      });
    }
  } catch (err) {
    log.warn('[enrich] getConversationMember (from) failed', {
      conv: convId.slice(0, 14),
      err: (err as Error).message,
    });
  }
}

// ── (A) image token ───────────────────────────────────────────────────────────

interface RawAttachment {
  contentType?: string;
  contentUrl?: string;
}

function hasDownloadableImage(activity: Activity): boolean {
  const atts = Array.isArray(activity.attachments) ? (activity.attachments as RawAttachment[]) : [];
  return atts.some(
    (a) =>
      typeof a?.contentType === 'string' &&
      a.contentType.toLowerCase().startsWith('image/') &&
      typeof a.contentUrl === 'string' &&
      /^https?:\/\//i.test(a.contentUrl),
  );
}

async function mintConnectorToken(authConfig: AuthConfiguration, tokenProvider?: AuthProvider): Promise<AttachmentToken | undefined> {
  const provider = tokenProvider ?? new MsalTokenProvider();
  const token = await provider.getAccessToken(authConfig, CONNECTOR_SCOPE);
  if (!token) return undefined;
  return { token, expiresAt: decodeJwtExpiry(token) };
}

function decodeJwtExpiry(jwt: string): string | undefined {
  try {
    const parts = jwt.split('.');
    if (parts.length < 2) return undefined;
    const payload = JSON.parse(Buffer.from(parts[1], 'base64url').toString('utf8')) as { exp?: number };
    return typeof payload.exp === 'number' ? new Date(payload.exp * 1000).toISOString() : undefined;
  } catch {
    return undefined;
  }
}
