// Copyright (c) Microsoft Corporation.
// Licensed under the MIT License.

// Privacy-preserving id helpers for usage telemetry (issue #111).
//
// Rules:
//   - Message / activity ids are TRUNCATED in logs + telemetry — enough to
//     correlate within a short window, never the full id.
//   - Conversation ids are kept in FULL and split into their channel + thread
//     parts so channel threads count as DISTINCT conversations. A Teams channel
//     post carries `19:<channel>@thread.tacv2;messageid=<rootId>`; the
//     `;messageid=` suffix is the thread root. 1:1 (`a:...`) and group
//     (`19:...@thread.v2`) ids have no suffix → thread === channel.
//   - NEVER a user identity, conversation title, or message content.

const MSG_ID_KEEP = 12;
const THREAD_SEP = ';messageid=';

/** Truncate a Teams message/activity id for logs + telemetry. */
export function truncMsgId(id: string | undefined | null): string {
  if (!id) return '';
  return id.length <= MSG_ID_KEEP ? id : `${id.slice(0, MSG_ID_KEEP)}…`;
}

export interface ConvParts {
  /** Full conversation id (channel + thread suffix if any). */
  conv: string;
  /** The channel / chat id — everything before `;messageid=`. */
  channel: string;
  /** The thread root within a channel, when present (else undefined). */
  thread?: string;
}

/** Split a Teams conversation id into its channel + thread parts (full ids). */
export function splitConversation(convId: string | undefined | null): ConvParts {
  const conv = convId ?? '';
  const idx = conv.indexOf(THREAD_SEP);
  if (idx === -1) return { conv, channel: conv };
  return { conv, channel: conv.slice(0, idx), thread: conv.slice(idx + THREAD_SEP.length) };
}
