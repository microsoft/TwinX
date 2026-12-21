// Copyright (c) Microsoft Corporation.
// Licensed under the MIT License.

// bot_messages — one row per outbound Teams message the bot posts.
//
// Captures the Teams `messageId` returned by sendActivity so we can later:
//   - edit it (Mode B: `revise_last_reply` main-agent tool → updateActivity)
//   - identify which message a user reacted to (messageReaction.replyToId)
//   - render reaction history in the UI
//
// `reactions_json` is a serialized JSON array of `{ type, userId, userName?,
// addedAt, removedAt? }` so we don't need a second table; reactions per bot
// message are bounded (one per user per emoji).
//
// Teams limits outbound edits to messages sent within the last ~30 days; the
// `edited_at` / `edit_count` columns let the UI / future code reason about
// staleness before attempting an update.

import type { Database } from 'better-sqlite3';

export interface BotMessageRow {
  messageId: string;
  conversationId: string;
  replyEventId: string;
  text: string;
  sentAt: number;
  editedAt: number | null;
  editCount: number;
  reactions: BotMessageReaction[];
  ref: string | null;
}

export interface BotMessageReaction {
  type: string;
  userId?: string;
  userName?: string;
  addedAt: number;
  removedAt?: number;
}

interface RawRow {
  messageId: string;
  conversationId: string;
  replyEventId: string;
  text: string;
  sentAt: number;
  editedAt: number | null;
  editCount: number;
  reactionsJson: string | null;
  ref: string | null;
}

export class BotMessagesRepo {
  constructor(private readonly db: Database) {}

  record(input: {
    messageId: string;
    conversationId: string;
    replyEventId: string;
    text: string;
    sentAt?: number;
    ref?: string | null;
  }): void {
    const sentAt = input.sentAt ?? Date.now();
    this.db
      .prepare(
        `INSERT OR REPLACE INTO bot_messages
           (message_id, conversation_id, reply_event_id, text, sent_at, edited_at, edit_count, reactions_json, ref)
         VALUES (?, ?, ?, ?, ?, NULL, 0, NULL, ?)`,
      )
      .run(input.messageId, input.conversationId, input.replyEventId, input.text, sentAt, input.ref ?? null);
  }

  getByMessageId(messageId: string): BotMessageRow | null {
    const row = this.db
      .prepare(
        `SELECT message_id as messageId, conversation_id as conversationId,
                reply_event_id as replyEventId, text, sent_at as sentAt,
                edited_at as editedAt, edit_count as editCount,
                reactions_json as reactionsJson, ref
           FROM bot_messages WHERE message_id = ?`,
      )
      .get(messageId) as RawRow | undefined;
    return row ? hydrate(row) : null;
  }

  remove(messageId: string): void {
    this.db.prepare('DELETE FROM bot_messages WHERE message_id = ?').run(messageId);
  }

  /** Most recent bot message for the conversation, or null if none. */
  latestForConversation(conversationId: string): BotMessageRow | null {
    const row = this.db
      .prepare(
        `SELECT message_id as messageId, conversation_id as conversationId,
                reply_event_id as replyEventId, text, sent_at as sentAt,
                edited_at as editedAt, edit_count as editCount,
                reactions_json as reactionsJson, ref
           FROM bot_messages
          WHERE conversation_id = ?
          ORDER BY sent_at DESC
          LIMIT 1`,
      )
      .get(conversationId) as RawRow | undefined;
    return row ? hydrate(row) : null;
  }

  /**
   * Find the most recent bot message tagged with `ref` in a conversation.
   * Used by the envelope `edit` op — the LLM picks a semantic ref at `send`
   * time and uses the same ref to address the message on future `edit`s.
   * Latest-match-wins (no uniqueness enforcement).
   */
  findByRef(conversationId: string, ref: string): BotMessageRow | null {
    const row = this.db
      .prepare(
        `SELECT message_id as messageId, conversation_id as conversationId,
                reply_event_id as replyEventId, text, sent_at as sentAt,
                edited_at as editedAt, edit_count as editCount,
                reactions_json as reactionsJson, ref
           FROM bot_messages
          WHERE conversation_id = ? AND ref = ?
          ORDER BY sent_at DESC
          LIMIT 1`,
      )
      .get(conversationId, ref) as RawRow | undefined;
    return row ? hydrate(row) : null;
  }

  /** Native SDK tool-call ids are globally unique, even when a channel-root
   *  send is promoted to a thread and the card's conversation id changes. */
  findLatestByRef(ref: string): BotMessageRow | null {
    const row = this.db.prepare(
      `SELECT message_id as messageId, conversation_id as conversationId,
              reply_event_id as replyEventId, text, sent_at as sentAt,
              edited_at as editedAt, edit_count as editCount,
              reactions_json as reactionsJson, ref
         FROM bot_messages WHERE ref = ?
         ORDER BY sent_at DESC LIMIT 1`,
    ).get(ref) as RawRow | undefined;
    return row ? hydrate(row) : null;
  }

  /** Most recent N bot messages with their refs — used for chat-history rendering. */
  recentForConversation(conversationId: string, limit = 50): BotMessageRow[] {
    const rows = this.db
      .prepare(
        `SELECT message_id as messageId, conversation_id as conversationId,
                reply_event_id as replyEventId, text, sent_at as sentAt,
                edited_at as editedAt, edit_count as editCount,
                reactions_json as reactionsJson, ref
           FROM bot_messages
          WHERE conversation_id = ?
          ORDER BY sent_at DESC
          LIMIT ?`,
      )
      .all(conversationId, limit) as RawRow[];
    return rows.map(hydrate);
  }

  /** Most recent N main-agent task cards recorded for a conversation, newest first. */
  listMainAgentCards(conversationId: string, limit = 50): BotMessageRow[] {
    const rows = this.db
      .prepare(
        `SELECT message_id as messageId, conversation_id as conversationId,
                reply_event_id as replyEventId, text, sent_at as sentAt,
                edited_at as editedAt, edit_count as editCount,
                reactions_json as reactionsJson, ref
           FROM bot_messages
          WHERE conversation_id = ?
            AND (ref LIKE 'main-agent:%' OR ref LIKE 'owner:%:main-agent:%' OR ref LIKE 'public:%:main-agent:%')
          ORDER BY sent_at DESC, rowid DESC
          LIMIT ?`,
      )
      .all(conversationId, limit) as RawRow[];
    return rows.map(hydrate);
  }

  /** Recent main-agent task cards still recorded as running (for boot/reconnect reconciliation). */
  listRunningMainAgentCards(sinceMs: number, limit = 50): BotMessageRow[] {
    const rows = this.db
      .prepare(
        `SELECT message_id as messageId, conversation_id as conversationId,
                reply_event_id as replyEventId, text, sent_at as sentAt,
                edited_at as editedAt, edit_count as editCount,
                reactions_json as reactionsJson, ref
           FROM bot_messages
          WHERE sent_at >= ?
            AND (ref LIKE 'main-agent:%' OR ref LIKE 'owner:%:main-agent:%' OR ref LIKE 'public:%:main-agent:%')
            AND (text LIKE '%: running' OR text LIKE 'Elapsed %')
          ORDER BY sent_at DESC, rowid DESC
          LIMIT ?`,
      )
      .all(sinceMs, limit) as RawRow[];
    return rows.map(hydrate);
  }

  recordEdit(messageId: string, newText: string, at?: number): void {
    const editedAt = at ?? Date.now();
    this.db
      .prepare(
        `UPDATE bot_messages
            SET text = ?, edited_at = ?, edit_count = edit_count + 1
          WHERE message_id = ?`,
      )
      .run(newText, editedAt, messageId);
  }

  /** Append a single reaction (idempotent on type+userId — replaces any prior
   *  entry for the same user+type so we don't grow unbounded on repeated
   *  Teams events). */
  recordReaction(messageId: string, reaction: BotMessageReaction): void {
    const existing = this.getByMessageId(messageId);
    if (!existing) return;
    const same = (r: BotMessageReaction): boolean =>
      r.type === reaction.type && r.userId === reaction.userId;
    const next = [...existing.reactions.filter((r) => !same(r)), reaction];
    this.db
      .prepare(`UPDATE bot_messages SET reactions_json = ? WHERE message_id = ?`)
      .run(JSON.stringify(next), messageId);
  }

  /** Mark a reaction as removed (Teams fires reactionsRemoved separately). */
  removeReaction(messageId: string, type: string, userId: string | undefined, at?: number): void {
    const existing = this.getByMessageId(messageId);
    if (!existing) return;
    const removedAt = at ?? Date.now();
    const next = existing.reactions.map((r) => {
      if (r.type === type && r.userId === userId && !r.removedAt) {
        return { ...r, removedAt };
      }
      return r;
    });
    this.db
      .prepare(`UPDATE bot_messages SET reactions_json = ? WHERE message_id = ?`)
      .run(JSON.stringify(next), messageId);
  }
}

function hydrate(raw: RawRow): BotMessageRow {
  let reactions: BotMessageReaction[] = [];
  if (raw.reactionsJson) {
    try {
      const parsed = JSON.parse(raw.reactionsJson);
      if (Array.isArray(parsed)) reactions = parsed;
    } catch { /* swallow — keep empty */ }
  }
  return {
    messageId: raw.messageId,
    conversationId: raw.conversationId,
    replyEventId: raw.replyEventId,
    text: raw.text,
    sentAt: raw.sentAt,
    editedAt: raw.editedAt,
    editCount: raw.editCount,
    reactions,
    ref: raw.ref,
  };
}
