// Copyright (c) Microsoft Corporation.
// Licensed under the MIT License.

import type { Database } from 'better-sqlite3';
import type { MessageCursor } from './message-cursor.js';
import { join } from 'node:path';
import { createHash } from 'node:crypto';
import { currentConversationContext } from '../conversation-context.js';
import { LocalHistoryFiles } from './local-history-files.js';
import { ConversationsRepo, channelScopeId, memberConversationId,
  isPendingChannelThread, isPersonalChatScopeId, isPersonalTaskConversationId } from './conversations.js';

export interface LocalHistoryMessage {
  id: string;
  conversationId: string;
  ts: number;
  actorKind: string;
  actorId: string | null;
  actorName: string | null;
  text: string;
  messageId: string | null;
}

export interface LocalHistoryThread {
  folder: string;
  channelsFolder?: string;
  threadFile: string;
  title: string;
  sourceUrl: string | null;
  startedAt: number;
  startTimeSource: 'recorded root message' | 'first recorded message' | 'first observed';
}

/**
 * Export the locally captured conversation transcript, not the SDK execution
 * journal. Private invokes, model drafts and rejected/undelivered output are
 * not conversation-visible evidence.
 */
export class LocalHistoryRepo {
  readonly files?: LocalHistoryFiles;
  private readonly triggers: string[] = [];

  constructor(private readonly db: Database, private readonly dataDir?: string) {
    if (!dataDir) return;
    const rows = db.prepare(`SELECT DISTINCT conversation_id AS id FROM events
      UNION SELECT DISTINCT 'test.' || test_chat_id AS id FROM test_chat_events`).all() as { id: string }[];
    this.files = new LocalHistoryFiles(join(dataDir, 'chat-history'), id => this.page({
      conversationIds: [id], limit: Number.MAX_SAFE_INTEGER,
      ...(id.startsWith('test.') ? { testChatId: id.slice(5) } : {}),
    }), id => this.context(id), rows.map(row => row.id));
    db.function('local_history_changed', (id: string) => { this.files!.changed(id); return null; });
    for (const [table, column, prefix] of [
      ['events', 'conversation_id', ''], ['bot_messages', 'conversation_id', ''],
      ['test_chat_events', 'test_chat_id', 'test.'], ['conversations', 'id', ''],
    ]) {
      for (const operation of ['INSERT', 'UPDATE', 'DELETE']) {
        const old = operation !== 'INSERT' ? `SELECT local_history_changed('${prefix}' || OLD.${column});` : '';
        const next = operation !== 'DELETE' ? `SELECT local_history_changed('${prefix}' || NEW.${column});` : '';
        const name = `local_history_${table}_${operation}`;
        this.triggers.push(name);
        db.exec(`CREATE TEMP TRIGGER ${name}
          AFTER ${operation} ON ${table} BEGIN ${old} ${next} END`);
      }
    }
    for (const operation of ['INSERT', 'UPDATE', 'DELETE']) {
      const name = `local_history_deliveries_${operation}`;
      const references = operation === 'INSERT' ? ['NEW'] : operation === 'DELETE' ? ['OLD'] : ['OLD', 'NEW'];
      this.triggers.push(name);
      db.exec(`CREATE TEMP TRIGGER ${name} AFTER ${operation} ON bot_message_deliveries BEGIN
        ${references.map(ref => `SELECT local_history_changed(conversation_id) FROM events WHERE id=${ref}.id;`).join('\n')}
        END`);
    }
    for (const { id } of rows) this.files.changed(id);
  }

  context(conversationId: string): LocalHistoryThread | undefined {
    if (!this.dataDir) return undefined;
    const hash = (value: string) => createHash('sha256').update(value).digest('hex');
    let category: string, scope: string, title: string, sourceUrl: string | null = null;
    let firstObserved: number, rootMessageId: string | null = null;
    const testChatId = conversationId.startsWith('test.') ? conversationId.slice(5) : undefined;
    if (testChatId !== undefined) {
      const testChat = this.db.prepare('SELECT created_at AS createdAt FROM test_chats WHERE id=?')
        .get(testChatId) as { createdAt: number } | undefined;
      if (!testChat) return undefined;
      category = 'test-chats';
      scope = conversationId;
      title = `Test chat ${testChatId}`;
      firstObserved = testChat.createdAt;
    } else {
      const conv = new ConversationsRepo(this.db).get(conversationId);
      if (!conv?.tenantId || !['channel', 'personal', 'groupChat'].includes(conv.kind)
        || isPendingChannelThread(conv.id) || isPersonalChatScopeId(conv.id)
        || isPersonalTaskConversationId(conv.id)) return undefined;
      category = conv.kind === 'channel' ? 'channels' : 'chats';
      title = conv.threadTitle ?? conv.displayName ?? conv.id;
      const context = currentConversationContext(conv);
      sourceUrl = context.teamsThreadUrl;
      rootMessageId = context.teams.rootMessageId;
      firstObserved = conv.firstSeenAt;
      scope = `${conv.tenantId.toLowerCase()}\n${conv.kind === 'channel'
        ? channelScopeId(conv.id, conv.kind) ?? conv.id
        : conv.teamsChatId ?? memberConversationId(conv.chatParentId ?? conv.personalScopeId ?? conv.id)}`;
    }
    const input = { conversationIds: [conversationId], limit: 1, originalTimestamps: true,
      ...(testChatId !== undefined ? { testChatId } : {}) };
    const root = rootMessageId ? this.page({ ...input, messageId: rootMessageId })[0] : undefined;
    const first = root ?? this.page({ ...input, oldestFirst: true })[0];
    const startedAt = first?.ts ?? firstObserved;
    const stamp = new Date(startedAt).toISOString();
    const name = `${stamp.slice(0, 19).replace(/[-:]/g, '')}Z_${hash(conversationId).slice(0, 12)}.md`;
    const folder = join(this.dataDir, 'chat-history', category, hash(scope));
    return { folder, ...(testChatId === undefined ? { channelsFolder: join(this.dataDir, 'chat-history', 'channels') } : {}),
      threadFile: join(folder, stamp.slice(0, 7), name), title, sourceUrl, startedAt,
      startTimeSource: root ? 'recorded root message' : first ? 'first recorded message' : 'first observed' };
  }

  async close(): Promise<void> {
    if (!this.files) return;
    await this.files.close();
    if (this.db.open) for (const name of this.triggers.splice(0)) {
      this.db.exec(`DROP TRIGGER IF EXISTS ${name}`);
    }
  }

  page(input: {
    conversationIds: string[];
    messageId?: string;
    before?: MessageCursor;
    limit: number;
    testChatId?: string;
    oldestFirst?: boolean;
    originalTimestamps?: boolean;
  }): LocalHistoryMessage[] {
    if (!input.conversationIds.length) return [];
    const projection = input.testChatId ? `
      SELECT id, ? AS conversationId, ts, actor_kind AS actorKind,
        NULL AS actorId, actor_name AS actorName, text, NULL AS messageId
      FROM test_chat_events
      WHERE test_chat_id = ? AND kind IN ('message', 'botPosted')
        AND source IN ('user', 'bot') AND text IS NOT NULL
    ` : `
      SELECT e.id, e.conversation_id AS conversationId, e.ts,
        e.actor_kind AS actorKind, e.actor_id AS actorId, e.actor_name AS actorName,
        e.text, CASE WHEN e.id NOT GLOB '*[^0-9]*' THEN e.id ELSE NULL END AS messageId
      FROM events e
      WHERE e.conversation_id IN (SELECT value FROM json_each(?))
        AND json_valid(e.raw_json)
        AND e.kind IN ('message', 'mention', 'reply') AND e.source IN ('user', 'bot')
        AND json_extract(e.raw_json, '$.event.provenanceSource') = 'teams'
      UNION ALL
      SELECT e.id, b.conversation_id AS conversationId, ${input.originalTimestamps ? 'e.ts' : 'COALESCE(b.edited_at, e.ts)'} AS ts,
        e.actor_kind AS actorKind, e.actor_id AS actorId, e.actor_name AS actorName, b.text, b.message_id AS messageId
      FROM bot_messages b JOIN events e ON e.id = b.reply_event_id
      WHERE b.conversation_id IN (SELECT value FROM json_each(?)) AND e.conversation_id = b.conversation_id
        AND e.kind = 'botPosted' AND e.source = 'bot' AND json_valid(e.raw_json)
        AND (json_extract(e.raw_json, '$.activity.type') = 'message'
          OR (json_extract(e.raw_json, '$.promotedFromAutoDeleteInterim') = 1
            AND json_extract(e.raw_json, '$.op') = 'send'))
        AND json_type(e.raw_json, '$.activity.recipient') IS NULL
        AND COALESCE(json_extract(e.raw_json, '$.notificationFor'), '') = ''
        AND NOT EXISTS (SELECT 1 FROM bot_message_deliveries WHERE id = e.id)
        AND COALESCE(json_extract(e.raw_json, '$.op'), '') <> 'auto-delete-interim'
    `;
    return this.db.prepare(`
      WITH visible AS (${projection})
      SELECT * FROM visible
      WHERE text IS NOT NULL AND TRIM(text) <> ''
        ${input.messageId ? 'AND (messageId = ? OR id = ?)' : ''}
        ${input.before ? 'AND (ts, id) < (?, ?)' : ''}
      ORDER BY ts ${input.oldestFirst ? 'ASC' : 'DESC'}, id ${input.oldestFirst ? 'ASC' : 'DESC'} LIMIT ?
    `).all(
      ...(input.testChatId ? [input.conversationIds[0], input.testChatId]
        : [JSON.stringify(input.conversationIds), JSON.stringify(input.conversationIds)]),
      ...(input.messageId ? [input.messageId, input.messageId] : []),
      ...(input.before ? [input.before.ts, input.before.id] : []),
      input.limit,
    ) as LocalHistoryMessage[];
  }
}
