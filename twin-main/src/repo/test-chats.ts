// Copyright (c) Microsoft Corporation.
// Licensed under the MIT License.

// test_chats table — persistent sandbox conversations tied to a base
// production conversation.
//
// A test chat:
// - inherits the base conv's contextPrompt + the current main agent prompts
// - has its own SDK session (never resumes from the base conv's session)
// - never posts to Teams
// - owns its own subagent_calls rows (conversationId = 'test.<id>')
// - persists across process restarts; only the owner explicitly deletes it

import type { Database } from 'better-sqlite3';
import { randomUUID } from 'node:crypto';

export interface TestChatRow {
  id: string;
  baseConversationId: string;
  displayName: string;
  sdkSessionId: string | null;
  createdAt: number;
  lastEventAt: number;
}

export interface InsertTestChatInput {
  baseConversationId: string;
  displayName: string;
}

/** Synthetic conversationId namespace used by the MCP layer for ownership
 *  scoping. Stable / reversible: `decodeTestChatConversationId('test.<id>') === '<id>'`. */
export function testChatConversationId(testChatId: string): string {
  return `test.${testChatId}`;
}
export function isTestChatConversationId(s: string): boolean {
  return s.startsWith('test.');
}
/** Inverse of testChatConversationId: strip the `test.` namespace prefix.
 *  Returns null when `s` is not a test-chat conversation id. */
export function decodeTestChatConversationId(s: string): string | null {
  return s.startsWith('test.') ? s.slice('test.'.length) : null;
}

export class TestChatsRepo {
  constructor(private readonly db: Database) {}

  insert(input: InsertTestChatInput): TestChatRow {
    const id = `tc_${randomUUID()}`;
    const now = Date.now();
    this.db
      .prepare(
        `INSERT INTO test_chats (id, base_conversation_id, display_name, created_at, last_event_at)
         VALUES (?, ?, ?, ?, ?)`,
      )
      .run(id, input.baseConversationId, input.displayName, now, now);
    return this.get(id)!;
  }

  get(id: string): TestChatRow | null {
    const row = this.db
      .prepare(
        `SELECT id, base_conversation_id as baseConversationId, display_name as displayName,
                sdk_session_id as sdkSessionId, created_at as createdAt, last_event_at as lastEventAt
           FROM test_chats WHERE id = ?`,
      )
      .get(id) as TestChatRow | undefined;
    return row ?? null;
  }

  listAll(): TestChatRow[] {
    return this.db
      .prepare(
        `SELECT id, base_conversation_id as baseConversationId, display_name as displayName,
                sdk_session_id as sdkSessionId, created_at as createdAt, last_event_at as lastEventAt
           FROM test_chats
          ORDER BY last_event_at DESC`,
      )
      .all() as TestChatRow[];
  }

  listByBaseConversation(baseConversationId: string): TestChatRow[] {
    return this.db
      .prepare(
        `SELECT id, base_conversation_id as baseConversationId, display_name as displayName,
                sdk_session_id as sdkSessionId, created_at as createdAt, last_event_at as lastEventAt
           FROM test_chats
          WHERE base_conversation_id = ?
          ORDER BY last_event_at DESC`,
      )
      .all(baseConversationId) as TestChatRow[];
  }

  setSdkSessionId(id: string, sessionId: string): void {
    this.db.prepare(`UPDATE test_chats SET sdk_session_id = ? WHERE id = ?`).run(sessionId, id);
  }

  setDisplayName(id: string, displayName: string): void {
    this.db.prepare(`UPDATE test_chats SET display_name = ? WHERE id = ?`).run(displayName, id);
  }

  touchLastEvent(id: string): void {
    this.db.prepare(`UPDATE test_chats SET last_event_at = ? WHERE id = ?`).run(Date.now(), id);
  }

  delete(id: string): void {
    // CASCADE in schema drops test_chat_events rows automatically.
    this.db.prepare(`DELETE FROM test_chats WHERE id = ?`).run(id);
  }
}
