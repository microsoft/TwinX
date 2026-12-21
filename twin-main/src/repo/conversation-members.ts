// Copyright (c) Microsoft Corporation.
// Licensed under the MIT License.

// conversation_members — chat/channel-root roster: {mri, aadOid?, displayName}.
// Channel posts (including provisional posts) share their bare root's roster.
//
// Populated automatically as Twin observes inbound activities:
//   - activity.from on every message (the speaker)
//   - activity.entities[type=mention].mentioned (people the speaker @'d)
//   - activity.membersAdded on conversationUpdate (bot install / roster events)
//
// Two ids per person:
//   - `mri`     the Teams conversation id (`29:…` / `8:orgid:…`). ALWAYS present.
//               This is the value Teams REQUIRES in entities[].mentioned.id to
//               actually notify someone, so it's what outbound @-rendering puts
//               on the wire. It's also the primary key.
//   - `aadOid`  the real AAD object id, resolved relay-side from the MRI. May be
//               absent (the relay lookup is best-effort). This is the stable,
//               LLM-facing handle (the same id used for owner gating); the model
//               writes `@[Name](aadOid)` and we map it back to the MRI here.
//
// Used at outbound render time (mention-render.ts) to resolve the handle the
// LLM writes to the proper Bot Framework `<at>` markup + entities[] so Teams
// renders a real, notifying mention. Display names can change (people rename
// themselves); we keep the latest seen on every upsert and never overwrite a
// known aadOid with a later NULL sighting.

import type { Database } from 'better-sqlite3';
import { memberConversationId } from './conversations.js';

export interface ConversationMember {
  conversationId: string;
  mri: string;
  aadOid: string | null;
  displayName: string;
  lastSeenAt: number;
}

const SELECT_COLS = `conversation_id as conversationId, mri, aad_oid as aadOid,
                     display_name as displayName, last_seen_at as lastSeenAt`;

export class ConversationMembersRepo {
  constructor(private readonly db: Database) {}

  upsert(input: {
    conversationId: string;
    mri: string;
    displayName: string;
    aadOid?: string | null;
    at?: number;
  }): void {
    if (!input.conversationId || !input.mri || !input.displayName) return;
    const now = input.at ?? Date.now();
    this.db
      .prepare(
        `INSERT INTO conversation_members (conversation_id, mri, aad_oid, display_name, last_seen_at)
         VALUES (?, ?, ?, ?, ?)
         ON CONFLICT(conversation_id, mri) DO UPDATE SET
           display_name = CASE
             WHEN trim(excluded.display_name) <> '' AND
               (excluded.last_seen_at >= conversation_members.last_seen_at OR trim(conversation_members.display_name) = '')
             THEN excluded.display_name ELSE conversation_members.display_name END,
           last_seen_at = MAX(conversation_members.last_seen_at, excluded.last_seen_at),
           aad_oid = CASE WHEN excluded.last_seen_at >= conversation_members.last_seen_at
             THEN COALESCE(NULLIF(trim(excluded.aad_oid), ''), NULLIF(trim(conversation_members.aad_oid), ''))
             ELSE COALESCE(NULLIF(trim(conversation_members.aad_oid), ''), NULLIF(trim(excluded.aad_oid), '')) END`,
      )
      .run(memberConversationId(input.conversationId), input.mri, input.aadOid?.trim() || null, input.displayName, now);
  }

  /** Look up by Teams MRI (the primary key). */
  getByMri(conversationId: string, mri: string): ConversationMember | null {
    const row = this.db
      .prepare(
        `SELECT ${SELECT_COLS} FROM conversation_members
          WHERE conversation_id = ? AND mri = ?`,
      )
      .get(memberConversationId(conversationId), mri) as ConversationMember | undefined;
    return row ?? null;
  }

  /** Look up by the real AAD object id (the LLM-facing handle). */
  getByAadOid(conversationId: string, aadOid: string): ConversationMember | null {
    if (!aadOid) return null;
    const row = this.db
      .prepare(
        `SELECT ${SELECT_COLS} FROM conversation_members
          WHERE conversation_id = ? AND aad_oid = ? COLLATE NOCASE
          ORDER BY last_seen_at DESC LIMIT 1`,
      )
      .get(memberConversationId(conversationId), aadOid) as ConversationMember | undefined;
    return row ?? null;
  }

  /** Case-insensitive display-name fallback (used when no/unknown aadOid). */
  getByName(conversationId: string, name: string): ConversationMember | null {
    if (!name) return null;
    const row = this.db
      .prepare(
        `SELECT ${SELECT_COLS} FROM conversation_members
          WHERE conversation_id = ? AND display_name = ? COLLATE NOCASE
          ORDER BY last_seen_at DESC LIMIT 1`,
      )
      .get(memberConversationId(conversationId), name) as ConversationMember | undefined;
    return row ?? null;
  }

  /**
   * Collision-safe display-name lookup. Returns the member ONLY when the
   * (conversation, case-insensitive display_name) maps to exactly one DISTINCT
   * `mri`. When two or more people in the conversation share a display name we
   * return null so the caller leaves the mention as plain text rather than risk
   * notifying the WRONG person (a real, observed collision in prod). The
   * single-match case behaves exactly like `getByName`. This is additive:
   * `getByName` is left intact for any caller that wants the legacy behavior.
   */
  getUniqueByName(conversationId: string, name: string): ConversationMember | null {
    if (!name) return null;
    const rows = this.db
      .prepare(
        `SELECT ${SELECT_COLS} FROM conversation_members
          WHERE conversation_id = ? AND display_name = ? COLLATE NOCASE
          ORDER BY last_seen_at DESC`,
      )
      .all(memberConversationId(conversationId), name) as ConversationMember[];
    if (rows.length === 0) return null;
    const distinctMri = new Set(rows.map((r) => r.mri));
    if (distinctMri.size > 1) return null; // ambiguous → caller must leave it literal
    return rows[0];
  }

  listForConversation(conversationId: string): ConversationMember[] {
    return this.db
      .prepare(
        `SELECT ${SELECT_COLS} FROM conversation_members
          WHERE conversation_id = ?
          ORDER BY last_seen_at DESC`,
      )
      .all(memberConversationId(conversationId)) as ConversationMember[];
  }

  countsByConversation(): Map<string, number> {
    const rows = this.db.prepare(`
      SELECT conversation_id AS conversationId, COUNT(*) AS count
        FROM conversation_members GROUP BY conversation_id
    `).all() as { conversationId: string; count: number }[];
    return new Map(rows.map((row) => [row.conversationId, row.count]));
  }
}
