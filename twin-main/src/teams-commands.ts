// Copyright (c) Microsoft Corporation.
// Licensed under the MIT License.

import { createHash } from 'node:crypto';
import type { Database } from 'better-sqlite3';
import { z } from 'zod';
import type { TeamsCommandReply } from '../../protocol/relay.js';
import type { AgentConfig } from './config.js';
import {
  channelScopeId,
  chatThreadConversationId,
  isChannelScopeId,
  isPersonalChatScopeId,
  isPendingChannelThread,
  personalMessageThreadConversationId,
  personalMessageThreadParentId,
  type ConversationRow,
  type ConversationsRepo,
} from './repo/conversations.js';
import { isTeamsChatId } from './teams-links.js';
import type { GlobalUsersRepo } from './repo/global-users.js';
import { getLogger } from './log.js';
import { credentialWarning, inboundCredential } from './diagnostic-redaction.js';
import { isModelCommandInput } from './agent/model-command.js';
import { SessionLifecycleError } from './agent/session-lifecycle.js';
import { parseLoginCommand } from './agent/copilot-login.js';
import { currentConversationContext } from './conversation-context.js';
import { downloadInboundImages, type InboundImage } from './teams-attachments.js';
import {
  buildCommandCards,
  buildCommandSuggestedActions,
  isCommandShareable,
  shouldRenderCommandCard,
} from './agent/command-cards.js';

export interface OwnerCommandContext {
  actorOid: string;
  commandId: string;
  source: 'teams' | 'console';
  memoryCardId?: string;
  authorizeSetting?: () => void;
  images?: InboundImage[];
}

export function isManualSettingsConversation(kind: ConversationRow['kind']): boolean {
  return kind === 'personal' || kind === 'groupChat' || kind === 'channel';
}

export interface CommandReply extends TeamsCommandReply {}

export interface CommandRecord {
  sequence: number;
  id: string;
  conversationId: string;
  source: 'teams' | 'console';
  command: string;
  scope: 'conversation' | 'bot';
  status: 'running' | 'completed' | 'failed' | 'confirmation-required' | 'unknown';
  createdAt: number;
  finishedAt: number | null;
  result: CommandReply | null;
}

export class CommandRequestError extends Error {
  constructor(readonly status: number, message: string) { super(message); }
}

const commandText = z.string().max(2048);

const ConsoleRequest = z.object({
  requestId: z.string().uuid(),
  command: commandText,
}).strict();

const HistoryQuery = z.object({
  before: z.coerce.number().int().positive().safe().optional(),
  day: z.iso.date().optional(),
}).strict();

const HISTORY_COLUMNS = `sequence, id, conversation_id AS conversationId, source, command, scope, status,
  created_at AS createdAt, finished_at AS finishedAt, result_json AS resultJson`;

const Request = z.object({
  botAppId: z.string().uuid(),
  tenantId: z.string().uuid(),
  actorOid: z.string().uuid(),
  conversationId: z.string().min(1).max(1024),
  chatId: z.string().min(1).max(2048).optional(),
  chatRootMessageId: z.string().regex(/^\d+$/).optional(),
  activityId: z.string().min(1).max(256),
  command: commandText,
  deadline: z.number().finite(),
  ownerManualSetting: z.literal(true).optional(),
  attachments: z.array(z.object({
    contentType: z.string().startsWith('image/'),
    contentUrl: z.url(),
    name: z.string().optional(),
  }).strict()).optional(),
  attachmentToken: z.object({ token: z.string(), expiresAt: z.string().optional() }).strict().optional(),
}).strict();

export const TEAMS_COMMANDS = [
  'usage', 'context', 'session', 'env', 'model', 'autopilot', 'plan', 'compact', 'mcp', 'skills',
  'help', 'status', 'progress', 'todos', 'stop', 'new-session', 'restart', 'restart-copilot', 'login',
  'enable', 'disable', 'setting', 'diagnose', 'btw', 'ask',
] as const;

export function teamsCommandHelp(nativeCommands?: readonly string[]): CommandReply {
  const native = [
    ['usage', '`/usage` - Usage'],
    ['context', '`/context` - Context window'],
    ['session', '`/session [info|files|plan|checkpoints [n]]` - Details'],
    ['env', '`/env` - Environment'],
    ['autopilot', '`/autopilot` - Toggle agent mode'],
    ['plan', '`/plan` - Toggle Plan mode'],
    ['model', '`/model [id] [effort=...] [tier=default|long_context] [scope=global]` - Model'],
    ['compact', '`/compact [focus]` - Compact context'],
    ['mcp', '`/mcp list` - MCP servers'],
    ['skills', '`/skills [list|info name]` - Skills'],
  ].filter(([name]) => !nativeCommands || nativeCommands.includes(name)).map(([, line]) => `- ${line}`);
  return { ok: true, markdown: true, text: [
    ...(native.length ? ['**Copilot**', ...native, ''] : []),
    '**Twin**',
    '- `/status` - Chat status',
    '- `/progress` - Turn progress',
    '- `/todos` - Session todos',
    '- `/btw <question>` / `/ask <question>` - Side question',
    '- `/stop` - Stop current turn',
    '- `/restart` - Restart worker',
    '- `/restart-copilot confirm` - Restart runtime',
    '- `/new-session confirm` - Reset context',
    '- `/login` - Copilot accounts (1:1)',
    '- `/enable` / `/disable [target]` - Toggle chat',
    '- `/setting list` - Settings',
    '- `/diagnose [instruction]` - Diagnose thread',
    ...(nativeCommands ? [] : ['', 'Most Copilot commands need an active session. `/model` also works before the first task.']),
  ].join('\n') };
}

const NO_ARG_COMMANDS = new Set([
  'usage', 'context', 'env', 'autopilot', 'plan', 'help', 'status', 'progress', 'todos', 'stop', 'restart',
]);

function extractCommandName(text: string, botAppId?: string): string | null {
  const raw = text.trim().replace(/^\/\s*/, '');
  const legacy = botAppId ? `twin-${botAppId.slice(0, 8).toLowerCase()}:usage` : undefined;
  const command = (raw === legacy ? 'usage' : raw) || 'help';
  const match = /^([a-z][a-z-]*)(?:\s+([\s\S]*))?$/i.exec(command);
  if (!match) return null;
  const name = match[1].toLowerCase();
  return TEAMS_COMMANDS.some(known => known === name) ? name : null;
}

export function unsupportedCommandReply(text: string, botAppId?: string): CommandReply {
  const name = extractCommandName(text, botAppId);
  if (!name) return { ok: false, text: 'Unsupported command or arguments. Use /help. Nothing was sent to the model.' };
  if (NO_ARG_COMMANDS.has(name)) {
    return {
      ok: false, markdown: true,
      text: `Unsupported command arguments for \`/${name}\`. \`/${name}\` does not accept arguments; send \`/${name}\` by itself. Nothing was sent to the model.`,
    };
  }
  const usage: Partial<Record<string, string>> = {
    'new-session': 'Use `/new-session` or `/new-session confirm`.',
    'restart-copilot': 'Use `/restart-copilot` or `/restart-copilot confirm`.',
    session: 'Use `/session [info|files|plan|checkpoints [n]]`.',
    mcp: 'Use `/mcp list`.',
    skills: 'Use `/skills [list|info <name>]`.',
    model: 'Use `/model [id] [effort=...] [tier=default|long_context] [scope=global]`.',
    login: 'Use `/login`, `/login github`, `/login <host.ghe.com>`, `/login switch <number|login>`, `/login logout`, or `/login cancel` in your Owner 1:1.',
    enable: 'Use `/enable` for the current chat or channel, or `/enable <target>` from your Owner 1:1 or Console.',
    disable: 'Use `/disable` for the current chat or channel, or `/disable <target>` from your Owner 1:1 or Console.',
  };
  const hint = usage[name];
  if (!hint) return { ok: false, text: 'Unsupported command or arguments. Use /help. Nothing was sent to the model.' };
  return {
    ok: false, markdown: true,
    text: `Unsupported command arguments for \`/${name}\`. ${hint} Nothing was sent to the model.`,
  };
}

export function parseTeamsCommand(text: string, botAppId?: string): { name: string; input: string } | null {
  const raw = text.trim().replace(/^\/\s*/, '');
  const legacy = botAppId ? `twin-${botAppId.slice(0, 8).toLowerCase()}:usage` : undefined;
  const command = (raw === legacy ? 'usage' : raw) || 'help';
  const match = /^([a-z][a-z-]*)(?:\s+([\s\S]*))?$/i.exec(command);
  if (!match || !TEAMS_COMMANDS.some(name => name === match[1].toLowerCase())) return null;
  const name = match[1].toLowerCase(), input = (match[2] ?? '').trim();
  if (NO_ARG_COMMANDS.has(name) && input) return null;
  if (name === 'session') {
    const norm = input.replace(/\s+/g, ' ').toLowerCase();
    return /^(?:info|files|plan|checkpoints(?: [1-9]\d{0,2})?)?$/.test(norm) ? { name, input: norm } : null;
  }
  if (name === 'mcp') {
    const norm = input.toLowerCase();
    return /^(?:list)?$/.test(norm) ? { name, input: norm } : null;
  }
  if (name === 'skills') {
    const parsed = /^(?:(list)|(info)\s+([\w.-]+))?$/i.exec(input);
    if (!parsed) return null;
    return { name, input: parsed[1] ? 'list' : parsed[2] ? `info ${parsed[3]}` : '' };
  }
  if (name === 'model' && !isModelCommandInput(input)) return null;
  if (['new-session', 'restart-copilot'].includes(name)) {
    const norm = input.toLowerCase();
    return !norm || norm === 'confirm' ? { name, input: norm } : null;
  }
  if (name === 'login') {
    const norm = input.replace(/\s+/g, ' ');
    return parseLoginCommand(norm) ? { name, input: norm } : null;
  }
  if (name === 'enable' || name === 'disable') {
    if (/[\r\n]/.test(input)) return null;
    return { name, input };
  }
  return { name, input };
}

export function extractTeamsConversationIdFromUrl(raw: string): string | null {
  const trimmed = raw.trim().replace(/^<(.+)>$/, '$1').trim();
  if (!/^https?:\/\//i.test(trimmed)) return null;
  let url: URL;
  try { url = new URL(trimmed); } catch { return null; }
  if (!/(?:^|\.)teams\.(?:microsoft\.com|cloud\.microsoft|live\.com|microsoft\.us)$/i.test(url.hostname)) return null;
  const pathMatch = /^\/l\/(?:message|channel|chat)\/([^/?#]+)/i.exec(url.pathname);
  if (pathMatch) {
    try {
      const decoded = decodeURIComponent(pathMatch[1]).trim();
      if (decoded) return decoded;
    } catch { /* fall through */ }
  }
  for (const key of ['channelId', 'chatId']) {
    const val = url.searchParams.get(key)?.trim();
    if (val) return val;
  }
  return null;
}

function conversationScopeLabel(row: ConversationRow): string {
  if (row.portalDisplayName?.trim()) return row.portalDisplayName.trim();
  if (row.displayName?.trim()) return row.displayName.trim();
  const team = row.channelMetadata?.teamName?.trim();
  const channel = row.channelMetadata?.channelName?.trim();
  if (team && channel) return `${team} / ${channel}`;
  if (channel) return channel;
  return row.id;
}

function scopeDisplayNames(row: ConversationRow): string[] {
  const names = new Set<string>();
  const team = row.channelMetadata?.teamName?.trim();
  const channel = row.channelMetadata?.channelName?.trim();
  for (const value of [row.portalDisplayName, row.displayName, channel]) {
    const trimmed = value?.trim();
    if (trimmed) names.add(trimmed.toLowerCase());
  }
  if (team && channel) {
    names.add(`${team} / ${channel}`.toLowerCase());
    names.add(`${team} - ${channel}`.toLowerCase());
  }
  return [...names];
}

export function resolveConversationToggleTarget(
  conversations: Pick<ConversationsRepo, 'get' | 'list' | 'listTopLevel' | 'configScopeId'>,
  rawTarget: string,
  expectedTenantId?: string | null,
): { ok: true; scope: ConversationRow } | { ok: false; text: string; markdown?: boolean; candidates?: Array<{ id: string; label: string }> } {
  const sameTenant = (row: ConversationRow | null | undefined): row is ConversationRow =>
    !!row && !row.id.startsWith('test.')
    && (!expectedTenantId || (!!row.tenantId && row.tenantId.toLowerCase() === expectedTenantId.toLowerCase()));

  const resolveById = (candidateId: string): { ok: true; scope: ConversationRow } | { ok: false; ambiguous?: ConversationRow[] } => {
    const direct = conversations.get(candidateId);
    if (sameTenant(direct)) {
      const scope = conversations.get(conversations.configScopeId(direct.id));
      if (sameTenant(scope)) return { ok: true, scope };
    }
    if (!isPendingChannelThread(candidateId)) {
      const parentId = channelScopeId(candidateId);
      if (parentId) {
        const parent = conversations.get(parentId);
        if (sameTenant(parent) && parent.kind === 'channel') return { ok: true, scope: parent };
      }
    }
    const chatMatches = new Map<string, ConversationRow>();
    for (const row of conversations.list()) {
      if (!sameTenant(row) || row.teamsChatId !== candidateId) continue;
      const scope = conversations.get(conversations.configScopeId(row.id));
      if (sameTenant(scope)) chatMatches.set(scope.id, scope);
    }
    if (chatMatches.size === 1) return { ok: true, scope: [...chatMatches.values()][0] };
    if (chatMatches.size > 1) return { ok: false, ambiguous: [...chatMatches.values()] };
    return { ok: false };
  };

  const trimmed = rawTarget.trim().replace(/^<(.+)>$/, '$1').trim();
  if (!trimmed) return { ok: false, text: 'Provide a conversation ID, Teams link, or known chat/channel name.' };

  // 1. Exact ID (conversation ID, scope ID, channel thread ID, or Teams chat ID)
  const byId = resolveById(trimmed);
  if (byId.ok) return byId;
  if (byId.ambiguous) {
    const candidates = byId.ambiguous.slice(0, 8).map(row => ({ id: row.id, label: conversationScopeLabel(row) }));
    const lines = candidates.map(row => `- **${row.label}** (\`${row.id}\`)`);
    return {
      ok: false, markdown: true, candidates,
      text: `Multiple conversations match \`${trimmed}\`. Re-run with an exact scope ID:\n${lines.join('\n')}`,
    };
  }

  // 2. Teams URL
  if (/^https?:\/\//i.test(trimmed)) {
    const extracted = extractTeamsConversationIdFromUrl(trimmed);
    if (!extracted) {
      return { ok: false, text: 'Could not extract a Teams chat or channel ID from that link.' };
    }
    const byUrl = resolveById(extracted);
    if (byUrl.ok) return byUrl;
    if (byUrl.ambiguous) {
      const candidates = byUrl.ambiguous.slice(0, 8).map(row => ({ id: row.id, label: conversationScopeLabel(row) }));
      const lines = candidates.map(row => `- **${row.label}** (\`${row.id}\`)`);
      return {
        ok: false, markdown: true, candidates,
        text: `Multiple conversations match that Teams link. Re-run with an exact scope ID:\n${lines.join('\n')}`,
      };
    }
    return { ok: false, text: `No known chat or channel matches the Teams link (\`${extracted}\`).`, markdown: true };
  }

  // 3. Unambiguous root-scope display name (exact match preferred, then substring)
  const needle = trimmed.toLowerCase();
  const roots = conversations.listTopLevel().filter(sameTenant);
  const exact: ConversationRow[] = [];
  const partial: ConversationRow[] = [];
  for (const row of roots) {
    const names = scopeDisplayNames(row);
    if (names.includes(needle)) exact.push(row);
    else if (names.some(n => n.includes(needle))) partial.push(row);
  }
  const matches = exact.length > 0 ? exact : partial;
  if (matches.length === 1) return { ok: true, scope: matches[0] };
  if (matches.length > 1) {
    const candidates = matches.slice(0, 8).map(row => ({ id: row.id, label: conversationScopeLabel(row) }));
    const lines = candidates.map(row => `- **${row.label}** (\`${row.id}\`)`);
    const extra = matches.length > 8 ? `\n- …and ${matches.length - 8} more` : '';
    return {
      ok: false, markdown: true, candidates,
      text: `Multiple chats or channels match "${trimmed}". Re-run with an exact ID:\n${lines.join('\n')}${extra}`,
    };
  }
  return { ok: false, text: `No known chat or channel matches "${trimmed}". Provide a conversation ID, Teams link, or known chat/channel name.` };
}

export function formatConversationToggleReply(scope: ConversationRow, wantEnabled: boolean, wasEnabled: boolean): CommandReply {
  const label = conversationScopeLabel(scope);
  if (wasEnabled === wantEnabled) {
    return {
      ok: true, markdown: true,
      text: `**${label}** (\`${scope.id}\`) is already ${wantEnabled ? 'enabled' : 'disabled'}.`,
    };
  }
  return {
    ok: true, markdown: true,
    text: wantEnabled
      ? `Enabled **${label}** (\`${scope.id}\`). Twin will respond to the next message.`
      : `Disabled **${label}** (\`${scope.id}\`). Twin will ignore new messages here until re-enabled with \`/enable\`.`,
  };
}

export class TeamsCommands {
  private readonly pending = new Map<string, Promise<CommandReply>>();
  private readonly sharesInFlight = new Map<string, Promise<
    | { ok: true; messageId?: string; alreadyShared?: boolean; record?: CommandRecord }
    | { ok: false; code: string; message: string }
  >>();
  constructor(private readonly deps: {
    db: Database;
    config: () => Pick<AgentConfig, 'botAppId' | 'aadTenantId' | 'ownerOid'> & Partial<Pick<AgentConfig, 'displayName'>>;
    conversations: Pick<ConversationsRepo, 'getEffective'> & Partial<Pick<ConversationsRepo, 'chatThreadByAddress'>>;
    users: Pick<GlobalUsersRepo, 'getByStableId'>;
    run: (conversationId: string, name: string, input: string, actor?: OwnerCommandContext) => Promise<CommandReply>;
    onChange?: (record: CommandRecord) => void;
    supportsCommandCards?: () => boolean;
    supportsCommandSuggestedActions?: () => boolean;
    botDisplayName?: () => string;
  }) {}

  async handle(input: unknown, memoryCardId?: string): Promise<CommandReply> {
    try { return await this.start(input, 'teams', memoryCardId).completion; }
    catch (error) {
      if (error instanceof CommandRequestError) return { ok: false, text: error.message };
      throw error;
    }
  }

  async handleWithRecord(input: unknown, memoryCardId?: string): Promise<{ id?: string; reply: CommandReply; record?: CommandRecord }> {
    try {
      const started = this.start(input, 'teams', memoryCardId);
      const reply = await started.completion;
      return { id: started.id, reply, record: this.record(started.id) };
    } catch (error) {
      if (error instanceof CommandRequestError) return { reply: { ok: false, text: error.message } };
      throw error;
    }
  }

  getRecord(id: string): CommandRecord | undefined {
    const config = this.deps.config();
    const row = this.deps.db.prepare(`SELECT ${HISTORY_COLUMNS} FROM conversation_commands
      WHERE id = ? AND bot_id = ? AND actor_oid = ?`)
      .get(id, config.botAppId.toLowerCase(), config.ownerOid.toLowerCase()) as
      (Omit<CommandRecord, 'result'> & { resultJson: string | null }) | undefined;
    return row ? this.decodeRecord(row) : undefined;
  }

  async shareOnce(
    id: string,
    performShare: (record: CommandRecord) => Promise<
      | { ok: true; messageId?: string; alreadyShared?: boolean }
      | { ok: false; code: string; message: string }
    >,
  ): Promise<
    | { ok: true; messageId?: string; alreadyShared?: boolean; record?: CommandRecord }
    | { ok: false; code: string; message: string }
  > {
    const existing = this.sharesInFlight.get(id);
    if (existing) {
      const result = await existing;
      return result.ok ? { ...result, alreadyShared: true } : result;
    }
    const op = (async () => {
      const fresh = this.getRecord(id);
      if (!fresh?.result?.ok) {
        return { ok: false as const, code: 'NOT_FOUND', message: 'Command record not found or not shareable.' };
      }
      if (fresh.result.shared) {
        return {
          ok: true as const,
          messageId: fresh.result.shared.messageId,
          alreadyShared: true,
          record: fresh,
        };
      }
      const res = await performShare(fresh);
      if (!res.ok) return res;
      const updated = res.alreadyShared ? fresh : (this.markShared(id, res.messageId) ?? fresh);
      return {
        ok: true as const,
        messageId: res.messageId ?? updated.result?.shared?.messageId,
        alreadyShared: !!res.alreadyShared,
        record: updated,
      };
    })().finally(() => {
      if (this.sharesInFlight.get(id) === op) this.sharesInFlight.delete(id);
    });
    this.sharesInFlight.set(id, op);
    return op;
  }

  markShared(id: string, messageId?: string): CommandRecord | undefined {
    const current = this.getRecord(id);
    if (!current?.result) return current;
    const nextResult: CommandReply = {
      ...current.result,
      shared: { ...(messageId ? { messageId } : {}), at: Date.now() },
    };
    const json = JSON.stringify(nextResult);
    this.deps.db.transaction(() => {
      this.deps.db.prepare('UPDATE conversation_commands SET result_json = ? WHERE id = ?').run(json, id);
      this.deps.db.prepare('UPDATE teams_command_receipts SET result_json = ? WHERE id = ?').run(json, id);
    })();
    this.notify(id);
    return this.getRecord(id);
  }

  isSharedConversation(conversationId: string): boolean {
    const conv = this.deps.conversations.getEffective(conversationId);
    if (conv) return conv.kind === 'channel' || conv.kind === 'groupChat';
    if (conversationId.startsWith('a:') || personalMessageThreadParentId(conversationId)) return false;
    return conversationId.includes('@thread.tacv2') || conversationId.includes('@thread.v2');
  }

  buildCardForRecord(record: CommandRecord, isSharedConversation?: boolean): {
    card?: Record<string, unknown>;
    actionCard?: Record<string, unknown>;
  } {
    if (!record.result) return {};
    const parsed = parseTeamsCommand(record.command, this.deps.config().botAppId);
    const commandName = parsed?.name ?? record.command.replace(/^\//, '').split(/\s+/)[0]!.toLowerCase();
    return buildCommandCards({
      commandId: record.id,
      commandName,
      commandDisplay: record.command,
      reply: record.result,
      isSharedConversation: isSharedConversation ?? this.isSharedConversation(record.conversationId),
    });
  }

  diagnosticSource(conversationId: string): string | undefined {
    const conversation = this.deps.conversations.getEffective(conversationId);
    if (conversation?.kind !== 'channel') return undefined;
    const url = currentConversationContext(conversation).teamsThreadUrl;
    if (!url) return undefined;
    const config = this.deps.config();
    const rows = this.deps.db.prepare(`SELECT conversation_id AS source, result_json AS result
      FROM conversation_commands WHERE bot_id = ? AND actor_oid = ? AND status = 'completed'
        AND (command = '/diagnose' OR command LIKE '/diagnose %') AND result_json IS NOT NULL`)
      .all(config.botAppId.toLowerCase(), config.ownerOid.toLowerCase()) as { source: string; result: string }[];
    const sources = new Set<string>();
    for (const row of rows) {
      const result = z.object({ ok: z.literal(true), text: z.string() }).passthrough().parse(JSON.parse(row.result));
      // Legacy provenance comes only from the host's completed native-command receipt, never model/user prose.
      if (result.text.includes(`](${url})`)) sources.add(row.source);
    }
    if (sources.size > 1) throw new Error('The diagnostic post has conflicting native source receipts.');
    return [...sources][0];
  }

  submitConsole(conversationId: string, input: unknown): CommandRecord {
    const body = ConsoleRequest.parse(input), config = this.deps.config();
    const operation = this.start({
      botAppId: config.botAppId, tenantId: config.aadTenantId, actorOid: config.ownerOid,
      conversationId, activityId: body.requestId, command: body.command, deadline: Date.now() + 120_000,
    }, 'console');
    // Execution outlives the HTTP request, but is never queued or replayed.
    void operation.completion.catch(error => getLogger('teams-commands').error('console command persistence failed', {
      conversationId, commandId: operation.id, error: error instanceof Error ? error.stack : String(error),
    }));
    const record = this.record(operation.id);
    if (!record) throw new CommandRequestError(409, 'This command has an older receipt but no display history. Check /status before retrying.');
    return record;
  }

  private assertAccountAvailable(): void {
    const config = this.deps.config();
    if (this.deps.users.getByStableId(config.ownerOid)?.blockedAt)
      throw new CommandRequestError(403, 'Commands are unavailable for this account.');
  }

  assertConversation(conversationId: string): void {
    this.assertAccountAvailable();
    const config = this.deps.config();
    const conversation = this.deps.conversations.getEffective(conversationId);
    if (!conversation?.tenantId || conversation.tenantId.toLowerCase() !== config.aadTenantId.toLowerCase())
      throw new CommandRequestError(404, 'No known conversation matches this command.');
    if (isChannelScopeId(conversationId) || isPersonalChatScopeId(conversationId)
      || isPendingChannelThread(conversationId) || conversationId.startsWith('test.'))
      throw new CommandRequestError(400, 'Select a conversation or channel thread, not settings or a sandbox.');
  }

  history(conversationId: string, query: unknown = {}): { items: CommandRecord[]; nextBefore: number | null } {
    this.assertConversation(conversationId);
    const { before, day } = HistoryQuery.parse(query), config = this.deps.config();
    const start = day ? Date.parse(`${day}T00:00:00Z`) : 0;
    const rows = this.deps.db.prepare(`SELECT ${HISTORY_COLUMNS} FROM conversation_commands
      WHERE bot_id = ? AND actor_oid = ? AND conversation_id = ? AND sequence < ?
        AND created_at >= ? AND created_at < ? ORDER BY sequence DESC LIMIT 51`)
      .all(config.botAppId.toLowerCase(), config.ownerOid.toLowerCase(), conversationId,
        before ?? Number.MAX_SAFE_INTEGER, start, day ? start + 86_400_000 : Number.MAX_SAFE_INTEGER) as
      (Omit<CommandRecord, 'result'> & { resultJson: string | null })[];
    const page = rows.slice(0, 50).map(row => this.decodeRecord(row));
    return { items: page.reverse(), nextBefore: rows.length > 50 ? rows[49].sequence : null };
  }

  private decodeRecord(row: Omit<CommandRecord, 'result'> & { resultJson: string | null }): CommandRecord {
    const { resultJson, ...record } = row;
    const status = row.status === 'running' && !this.pending.has(row.id) ? 'unknown' : row.status;
    return { ...record, status, result: resultJson ? JSON.parse(resultJson) as CommandReply : null };
  }

  private record(id: string): CommandRecord | undefined {
    const row = this.deps.db.prepare(`SELECT ${HISTORY_COLUMNS} FROM conversation_commands WHERE id = ?`)
      .get(id) as (Omit<CommandRecord, 'result'> & { resultJson: string | null }) | undefined;
    return row ? this.decodeRecord(row) : undefined;
  }

  private notify(id: string): void {
    const record = this.record(id);
    if (!record) return;
    try { this.deps.onChange?.(record); }
    catch (error) {
      getLogger('teams-commands').error('command history fan-out failed', {
        commandId: id, error: error instanceof Error ? error.stack : String(error),
      });
    }
  }

  private start(input: unknown, source: CommandRecord['source'], memoryCardId?: string): { id: string; completion: Promise<CommandReply> } {
    const parsed = Request.safeParse(input);
    if (!parsed.success) throw new CommandRequestError(400, 'Invalid command request.');
    const request = parsed.data, config = this.deps.config();
    const same = (a: string, b: string) => a.toLowerCase() === b.toLowerCase();
    if (request.deadline < Date.now() || request.deadline > Date.now() + 125_000
      || !same(request.botAppId, config.botAppId) || !same(request.tenantId, config.aadTenantId)
      || !same(request.actorOid, config.ownerOid))
      throw new CommandRequestError(403, 'Commands are available only to this bot owner in its configured tenant.');
    const command = parseTeamsCommand(request.command, config.botAppId);
    let unseenChatThreadModel = false;
    if (source === 'teams' && request.chatRootMessageId && (request.chatId || command?.name === 'model')) {
      const { chatId, chatRootMessageId: root, conversationId } = request;
      const thread = chatId ? this.deps.conversations.chatThreadByAddress?.(chatId, root) : null;
      if (thread) {
        if (!thread.tenantId || !same(thread.tenantId, request.tenantId)
          || (command?.name === 'model' && thread.chatParentId !== conversationId && thread.id !== conversationId))
          throw new CommandRequestError(409, 'This thread does not match the command conversation.');
        request.conversationId = thread.id;
      } else if (root !== request.activityId) {
        const main = this.deps.conversations.getEffective(conversationId);
        // A recorded root on the personal main is not the child used for an inbound reply.
        if (command?.name === 'model') {
          if (!chatId || !isTeamsChatId(chatId))
            throw new CommandRequestError(409, 'Twin cannot resolve this thread without its chat address.');
          let child: string | undefined;
          if (!main) {
            child = personalMessageThreadConversationId(conversationId, root);
          } else if (main.enabled && !main.chatParentId && main.tenantId && same(main.tenantId, request.tenantId)
            && ((main.kind === 'groupChat' && (main.teamsChatId ?? main.id) === chatId)
              || (main.kind === 'personal' && (!main.teamsChatId || main.teamsChatId === chatId)))) {
            child = chatThreadConversationId(main.id, main.kind, root);
          }
          if (!child) throw new CommandRequestError(409, 'No enabled chat matches this thread.');
          request.conversationId = child;
          unseenChatThreadModel = true;
        } else if (main?.kind !== 'personal' || main.teamsChatId !== chatId || main.chatRootMessageId !== root) {
          throw new CommandRequestError(409, 'Twin has no session for this thread. Address the bot in the thread first.');
        }
      }
    }
    const conversation = this.deps.conversations.getEffective(request.conversationId);
    const firstPersonalContact = source === 'teams' && request.conversationId.startsWith('a:')
      && !request.conversationId.includes(';messageid=') && !conversation;
    const parentChannelId = source === 'teams' && !conversation
      && ((command?.name === 'enable' && !command.input) || command?.name === 'model')
      && !isPendingChannelThread(request.conversationId)
      ? channelScopeId(request.conversationId) : null;
    const parentChannel = parentChannelId ? this.deps.conversations.getEffective(parentChannelId) : null;
    const unseenChannelEnable = !!(command?.name === 'enable' && !command.input && parentChannel
      && parentChannel.kind === 'channel' && parentChannel.tenantId && same(parentChannel.tenantId, request.tenantId));
    const unseenChannelModel = !!(command?.name === 'model' && parentChannel
      && parentChannel.kind === 'channel' && parentChannel.enabled
      && parentChannel.tenantId && same(parentChannel.tenantId, request.tenantId));
    if (firstPersonalContact || unseenChannelEnable || unseenChannelModel || unseenChatThreadModel) {
      this.assertAccountAvailable();
    } else {
      this.assertConversation(request.conversationId);
      const allowDisabledEnable = command?.name === 'enable' && !command.input;
      if ((!conversation?.enabled && !allowDisabledEnable)
        || !conversation?.tenantId || !same(conversation.tenantId, request.tenantId))
        throw new CommandRequestError(409, 'No enabled, known conversation matches this command. Send a normal message first.');
    }
    const category = inboundCredential(request.command);
    if (category) {
      getLogger('teams-commands').warn('Inbound command blocked', { category });
      throw new CommandRequestError(400, credentialWarning(category));
    }
    const authorizeSetting = command?.name === 'setting' ? () => {
      const current = this.deps.config();
      if (source !== 'teams' || !request.ownerManualSetting || request.deadline < Date.now()
        || !same(request.actorOid, current.ownerOid) || !same(request.botAppId, current.botAppId)
        || !same(request.tenantId, current.aadTenantId))
        throw new CommandRequestError(403, 'Submit /setting yourself through the Teams command entry point.');
      this.assertConversation(request.conversationId);
      const row = this.deps.conversations.getEffective(request.conversationId);
      if (!row?.enabled || !isManualSettingsConversation(row.kind))
        throw new CommandRequestError(403, 'Use /setting in your enabled Teams 1:1, group chat, or channel thread.');
    } : undefined;
    authorizeSetting?.();
    if (firstPersonalContact) getLogger('teams-commands').info('personal command before session initialization', {
      conversationId: request.conversationId, activityId: request.activityId, command: command?.name ?? null,
    });

    const hash = (parts: string[]) => createHash('sha256').update(JSON.stringify(parts)).digest('hex');
    const parts = [request.botAppId, request.actorOid, request.conversationId, request.activityId];
    const id = hash(source === 'teams' ? parts : ['console', ...parts]);
    const fingerprint = hash([...(command ? [command.name, command.input] : ['invalid', request.command]),
      ...(memoryCardId ? [memoryCardId] : []),
      ...(request.attachments?.length ? [JSON.stringify(request.attachments)] : [])]);
    this.deps.db.prepare('DELETE FROM teams_command_receipts WHERE created_at < ?').run(Date.now() - 86_400_000);
    const prior = (this.deps.db.prepare('SELECT fingerprint, result_json AS result FROM teams_command_receipts WHERE id = ?')
      .get(id) ?? this.deps.db.prepare('SELECT fingerprint, result_json AS result FROM conversation_commands WHERE id = ?')
      .get(id)) as { fingerprint: string; result: string | null } | undefined;
    const commandDisplay = command?.name === 'setting' ? '/setting'
      : command ? `/${command.name}${command.input ? ` ${command.input}` : ''}` : request.command;
    const attachTeamsPresentation = (reply: CommandReply): CommandReply => {
      if (source !== 'teams' || !command) return reply;
      const isShared = this.isSharedConversation(request.conversationId);
      if (shouldRenderCommandCard(command.name, reply, isShared)) {
        if (!this.deps.supportsCommandCards?.()) return reply;
        const cards = buildCommandCards({
          commandId: id,
          commandName: command.name,
          commandDisplay,
          reply,
          isSharedConversation: isShared,
        });
        return cards.card || cards.actionCard ? { ...reply, ...cards } : reply;
      }
      if (reply.quickActions?.length && this.deps.supportsCommandSuggestedActions?.()) {
        const displayName = (this.deps.botDisplayName?.() ?? config.displayName ?? 'Twin').trim() || 'Twin';
        const suggestedActions = buildCommandSuggestedActions(
          { botAppId: config.botAppId, displayName },
          reply.quickActions,
          isShared,
        );
        if (suggestedActions) return { ...reply, suggestedActions };
      }
      return reply;
    };
    if (prior) {
      if (prior.fingerprint !== fingerprint) throw new CommandRequestError(409, 'Command activity changed; send a new command.');
      if (prior.result) return { id, completion: Promise.resolve(attachTeamsPresentation(JSON.parse(prior.result) as CommandReply)) };
      return { id, completion: this.pending.get(id) ?? Promise.resolve({
        ok: false, text: 'This command was already accepted, but its outcome is unknown after a restart. Check /status before retrying.',
      }) };
    }
    // A durable receipt prevents a retried activity from repeating a mutation after a crash.
    const createdAt = Date.now();
    this.deps.db.transaction(() => {
      this.deps.db.prepare('INSERT INTO teams_command_receipts(id, fingerprint, created_at) VALUES (?, ?, ?)')
        .run(id, fingerprint, createdAt);
      this.deps.db.prepare(`INSERT INTO conversation_commands
        (id, fingerprint, bot_id, actor_oid, conversation_id, source, command, scope, status, created_at)
        VALUES (?, ?, ?, ?, ?, ?, ?, ?, 'running', ?)`)
        .run(id, fingerprint, config.botAppId.toLowerCase(), config.ownerOid.toLowerCase(), request.conversationId,
          source, commandDisplay,
          command?.name === 'restart-copilot' || command?.name === 'login' ? 'bot' : 'conversation', createdAt);
    })();
    const operation = Promise.resolve().then(async (): Promise<CommandReply> => {
      let result: CommandReply;
      let status: CommandRecord['status'];
      try {
        if (!command) result = unsupportedCommandReply(request.command, config.botAppId);
        else if (firstPersonalContact) result = command.name === 'help'
          ? teamsCommandHelp()
          : (command.name === 'login' || command.name === 'model')
            ? await this.deps.run(request.conversationId, command.name, command.input, {
              actorOid: request.actorOid, commandId: id, source,
            })
            : { ok: false, text: 'No Copilot session for this chat yet. Send a normal message first.' };
        else {
          const imageCount = command.name === 'diagnose' ? request.attachments?.length ?? 0 : 0;
          const images = imageCount
            ? await downloadInboundImages(request, request.attachmentToken?.token) : undefined;
          if (images && images.length !== imageCount) result = {
            ok: false, text: `Could only download ${images.length} of ${imageCount} diagnosis images. No diagnosis was started. Resend the command with the images.`,
          };
          else result = ['memory', 'dream', 'diagnose', 'login', 'enable', 'disable', 'model'].includes(command.name) || authorizeSetting
            ? await this.deps.run(request.conversationId, command.name, command.input, {
              actorOid: request.actorOid, commandId: id, source, authorizeSetting,
              ...(['memory', 'dream'].includes(command.name) && memoryCardId ? { memoryCardId } : {}),
              ...(images?.length ? { images } : {}),
            })
            : await this.deps.run(request.conversationId, command.name, command.input);
        }
        status = !result.ok ? 'failed' : result.confirmationRequired ? 'confirmation-required' : 'completed';
      } catch (error) {
        getLogger('teams-commands').error('command failed', {
          conversationId: request.conversationId, activityId: request.activityId,
          command: command?.name, error: error instanceof Error ? error.stack : String(error),
        });
        result = { ok: false, text: error instanceof Error ? error.message : String(error) };
        status = error instanceof SessionLifecycleError
          && (error.code === 'CONVERSATION_BUSY' || error.code === 'NO_CONVERSATION_SESSION')
          ? 'failed' : 'unknown';
      }
      const shareable = command ? isCommandShareable(command.name, command.input, result) : false;
      const { card: _card, actionCard: _actionCard, suggestedActions: _sa, ...rest } = result;
      const persisted: CommandReply = { ...rest, ...(shareable ? { shareable: true } : {}) };
      this.deps.db.transaction(() => {
        this.deps.db.prepare('UPDATE teams_command_receipts SET result_json = ? WHERE id = ?').run(JSON.stringify(persisted), id);
        this.deps.db.prepare('UPDATE conversation_commands SET result_json = ?, status = ?, finished_at = ? WHERE id = ?')
          .run(JSON.stringify(persisted), status, Date.now(), id);
      })();
      this.notify(id);
      return attachTeamsPresentation(persisted);
    }).finally(() => this.pending.delete(id));
    this.pending.set(id, operation);
    this.notify(id);
    return { id, completion: operation };
  }
}
