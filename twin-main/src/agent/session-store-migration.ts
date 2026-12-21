// Copyright (c) Microsoft Corporation.
// Licensed under the MIT License.

import { existsSync, statSync } from 'node:fs';
import { mkdir, rename } from 'node:fs/promises';
import { homedir } from 'node:os';
import { basename, isAbsolute, join, relative, resolve } from 'node:path';
import { getLogger } from '../log.js';
import type { ConversationRow, ConversationsRepo } from '../repo/conversations.js';
import type { SessionsRepo } from '../repo/sessions.js';
import { collaborationConfigDirectory } from './peer-v2.js';
import { listInuseLocks, toLogShape } from './sdk-session-locks.js';

const log = getLogger('session-store-migration');

export function defaultCopilotConfigDirectory(configuredConfigDir?: string | null): string {
  if (configuredConfigDir) return resolve(configuredConfigDir);
  return resolve(process.env.COPILOT_HOME || join(homedir(), '.copilot'));
}

function normalizeForCompare(pathValue: string): string {
  const resolved = resolve(pathValue);
  return process.platform === 'win32' ? resolved.toLowerCase() : resolved;
}

export function isSameConfigDirectory(
  left?: string | null,
  right?: string | null,
): boolean {
  return normalizeForCompare(defaultCopilotConfigDirectory(left))
    === normalizeForCompare(defaultCopilotConfigDirectory(right));
}

export function isDefaultConfigDirectory(directory?: string | null): boolean {
  return !directory || isSameConfigDirectory(directory, undefined);
}

export function defaultLegacyCollaborationRoot(): string {
  return resolve(homedir(), '.copilot', 'twin-collaboration');
}

export function isLegacyCollaborationConfigDirectory(
  directory: string | null | undefined,
  legacyRoot = defaultLegacyCollaborationRoot(),
): boolean {
  if (!directory) return false;
  const rel = relative(normalizeForCompare(legacyRoot), normalizeForCompare(directory));
  return !!rel && !rel.startsWith('..') && !isAbsolute(rel);
}

function isSafeSessionId(sessionId: string): boolean {
  return !!sessionId && sessionId !== '.' && sessionId !== '..'
    && !isAbsolute(sessionId) && basename(sessionId) === sessionId;
}

function hasSessionEvents(sessionDir: string): boolean {
  try {
    return statSync(join(sessionDir, 'events.jsonl')).isFile();
  } catch {
    return false;
  }
}

export type LegacyMigrationOutcome =
  | { status: 'not_applicable'; configDirectory: string | undefined }
  | { status: 'cleared_without_session'; configDirectory: string | undefined }
  | { status: 'migrated'; sessionId: string; from: string; to: string; configDirectory: string | undefined }
  | { status: 'already_in_target'; sessionId: string; configDirectory: string | undefined }
  | { status: 'source_missing'; sessionId: string; configDirectory: string | undefined }
  | { status: 'skipped_conflict'; sessionId: string; from: string; to: string; configDirectory: string }
  | { status: 'skipped_locked'; sessionId: string; from: string; configDirectory: string }
  | { status: 'skipped_active_worker'; sessionId: string; from: string; configDirectory: string }
  | { status: 'failed'; sessionId: string; from: string; to: string; configDirectory: string; error: string };

export interface LegacyMigrationOptions {
  botAppId?: string;
  configuredConfigDir?: string;
  legacyRoot?: string;
  conversations: Pick<ConversationsRepo, 'get' | 'list' | 'setSessionConfigDirectory'>;
  sessions: Pick<SessionsRepo, 'get' | 'listAll'>;
  isConversationActive?: (conversationId: string) => boolean;
}

function resolveLegacySourceDirectory(
  conv: Pick<ConversationRow, 'id' | 'collaborationParentId' | 'sessionConfigDirectory'>,
  options: Pick<LegacyMigrationOptions, 'botAppId' | 'conversations' | 'legacyRoot'>,
): string | undefined {
  const legacyRoot = options.legacyRoot ?? defaultLegacyCollaborationRoot();
  if (conv.sessionConfigDirectory) {
    return isLegacyCollaborationConfigDirectory(conv.sessionConfigDirectory, legacyRoot)
      ? conv.sessionConfigDirectory
      : undefined;
  }
  const parentId = conv.collaborationParentId;
  if (!parentId) return undefined;
  const parentSaved = parentId !== conv.id ? options.conversations.get(parentId)?.sessionConfigDirectory : null;
  if (parentSaved && isLegacyCollaborationConfigDirectory(parentSaved, legacyRoot)) return parentSaved;
  if (!options.botAppId) return undefined;
  const computed = collaborationConfigDirectory(options.botAppId, parentId);
  return isLegacyCollaborationConfigDirectory(computed, legacyRoot) ? computed : undefined;
}

function persistFallbackDirectory(
  conversations: Pick<ConversationsRepo, 'setSessionConfigDirectory'>,
  conv: Pick<ConversationRow, 'id' | 'sessionConfigDirectory'>,
  legacyDir: string,
): void {
  if (conv.sessionConfigDirectory !== legacyDir) {
    conversations.setSessionConfigDirectory(conv.id, legacyDir);
  }
}

/**
 * Migrate one conversation's legacy `twin-collaboration/<hash>/session-state/<sid>`
 * back into the bot's effective default Copilot config directory.
 *
 * Strictly scoped to DB-owned sessions of this bot — never scans the filesystem.
 * Never overwrites an existing destination and never moves a session with a live
 * `inuse.<pid>.lock` or `inuse.<pid>.hold`.
 */
export async function migrateConversationLegacySession(
  conv: Pick<ConversationRow, 'id' | 'collaborationParentId' | 'sessionConfigDirectory'>,
  options: LegacyMigrationOptions,
): Promise<LegacyMigrationOutcome> {
  const legacyDir = resolveLegacySourceDirectory(conv, options);
  const targetDir = defaultCopilotConfigDirectory(options.configuredConfigDir);
  const fallbackReturn = options.configuredConfigDir;
  if (!legacyDir || isSameConfigDirectory(legacyDir, targetDir)) {
    return { status: 'not_applicable', configDirectory: conv.sessionConfigDirectory ?? fallbackReturn };
  }

  const sessionId = options.sessions.get(conv.id)?.mainSessionId;
  if (!sessionId) {
    if (conv.sessionConfigDirectory) {
      options.conversations.setSessionConfigDirectory(conv.id, null);
    }
    return { status: 'cleared_without_session', configDirectory: fallbackReturn };
  }

  if (!isSafeSessionId(sessionId)) {
    log.warn('legacy session migration skipped: invalid session id', {
      conversationId: conv.id, sessionId, legacyDir,
    });
    persistFallbackDirectory(options.conversations, conv, legacyDir);
    return {
      status: 'failed', sessionId, from: legacyDir, to: targetDir,
      configDirectory: legacyDir, error: 'INVALID_SESSION_ID',
    };
  }

  const srcDir = join(legacyDir, 'session-state', sessionId);
  const dstStateRoot = join(targetDir, 'session-state');
  const dstDir = join(dstStateRoot, sessionId);
  const srcExists = existsSync(srcDir);
  const srcHasEvents = srcExists && hasSessionEvents(srcDir);
  const dstHasEvents = hasSessionEvents(dstDir);

  if (!srcHasEvents) {
    if (conv.sessionConfigDirectory) {
      options.conversations.setSessionConfigDirectory(conv.id, null);
    }
    if (dstHasEvents) {
      log.info(
        srcExists
          ? 'legacy session directory has no events.jsonl; session already in default store'
          : 'legacy session already in default store; cleared stale pointer',
        { conversationId: conv.id, sessionId, from: srcDir, to: dstDir, legacyDir, targetDir },
      );
      return { status: 'already_in_target', sessionId, configDirectory: fallbackReturn };
    }
    if (srcExists) {
      log.warn('legacy session directory has no events.jsonl; skipping non-session shell', {
        conversationId: conv.id, sessionId, from: srcDir, to: dstDir, legacyDir, targetDir,
      });
    }
    return { status: 'source_missing', sessionId, configDirectory: fallbackReturn };
  }

  if (options.isConversationActive?.(conv.id)) {
    log.warn('legacy session migration skipped: active worker owns conversation', {
      conversationId: conv.id, sessionId, from: srcDir,
    });
    persistFallbackDirectory(options.conversations, conv, legacyDir);
    return { status: 'skipped_active_worker', sessionId, from: srcDir, configDirectory: legacyDir };
  }

  if (existsSync(dstDir)) {
    log.warn('legacy session migration skipped: destination already exists (refusing overwrite)', {
      conversationId: conv.id, sessionId, from: srcDir, to: dstDir, dstHasEvents,
    });
    persistFallbackDirectory(options.conversations, conv, legacyDir);
    return { status: 'skipped_conflict', sessionId, from: srcDir, to: dstDir, configDirectory: legacyDir };
  }

  const locks = await listInuseLocks(sessionId, legacyDir, { includeHold: true });
  const liveLocks = locks.filter(lock => lock.isAlive !== false);
  if (liveLocks.length > 0) {
    log.warn('legacy session migration skipped: live or unverified inuse lock/hold present', {
      conversationId: conv.id, sessionId, from: srcDir, liveLocks: toLogShape(liveLocks),
    });
    persistFallbackDirectory(options.conversations, conv, legacyDir);
    return { status: 'skipped_locked', sessionId, from: srcDir, configDirectory: legacyDir };
  }

  try {
    await mkdir(dstStateRoot, { recursive: true, mode: 0o700 });
    // Re-check right before rename; rename on an existing target also refuses overwrite on Windows.
    if (existsSync(dstDir)) {
      log.warn('legacy session migration skipped: destination appeared before rename', {
        conversationId: conv.id, sessionId, from: srcDir, to: dstDir,
      });
      persistFallbackDirectory(options.conversations, conv, legacyDir);
      return { status: 'skipped_conflict', sessionId, from: srcDir, to: dstDir, configDirectory: legacyDir };
    }
    await rename(srcDir, dstDir);
    options.conversations.setSessionConfigDirectory(conv.id, null);
    log.info('legacy session migrated to default store', {
      conversationId: conv.id, sessionId, from: srcDir, to: dstDir,
    });
    return { status: 'migrated', sessionId, from: srcDir, to: dstDir, configDirectory: fallbackReturn };
  } catch (error) {
    const message = error instanceof Error ? error.message : String(error);
    log.error('legacy session migration failed; keeping legacy path readable', {
      conversationId: conv.id, sessionId, from: srcDir, to: dstDir, error: message,
    });
    if (existsSync(srcDir) && !existsSync(dstDir)) {
      persistFallbackDirectory(options.conversations, conv, legacyDir);
    }
    return {
      status: 'failed', sessionId, from: srcDir, to: dstDir,
      configDirectory: existsSync(srcDir) ? legacyDir : (fallbackReturn ?? legacyDir),
      error: message,
    };
  }
}

export interface LegacyMigrationSummary {
  scanned: number;
  migrated: number;
  cleared: number;
  alreadyInTarget: number;
  sourceMissing: number;
  skippedConflict: number;
  skippedLocked: number;
  skippedActiveWorker: number;
  failed: number;
}

/**
 * Startup migration pass for this bot only: iterates only rows recorded in this
 * bot's `conversations` table (never scans `~/.copilot/twin-collaboration/`).
 * Children are migrated before clearing their parent's `session_config_directory`
 * so any child that relied on its parent's saved legacy pointer still resolves it.
 */
export async function migrateBotIsolatedSessions(
  options: LegacyMigrationOptions,
): Promise<LegacyMigrationSummary> {
  const summary: LegacyMigrationSummary = {
    scanned: 0, migrated: 0, cleared: 0, alreadyInTarget: 0, sourceMissing: 0,
    skippedConflict: 0, skippedLocked: 0, skippedActiveWorker: 0, failed: 0,
  };
  const all = options.conversations.list();
  // Process child threads before parents so a child without its own saved
  // session_config_directory can still read its parent's legacy directory.
  const ordered = [
    ...all.filter(conv => !!conv.collaborationParentId && conv.collaborationParentId !== conv.id),
    ...all.filter(conv => !conv.collaborationParentId || conv.collaborationParentId === conv.id),
  ];
  for (const conv of ordered) {
    if (!conv.sessionConfigDirectory && !conv.collaborationParentId) continue;
    summary.scanned++;
    const result = await migrateConversationLegacySession(conv, options);
    switch (result.status) {
      case 'migrated': summary.migrated++; break;
      case 'cleared_without_session': summary.cleared++; break;
      case 'already_in_target': summary.alreadyInTarget++; break;
      case 'source_missing': summary.sourceMissing++; break;
      case 'skipped_conflict': summary.skippedConflict++; break;
      case 'skipped_locked': summary.skippedLocked++; break;
      case 'skipped_active_worker': summary.skippedActiveWorker++; break;
      case 'failed': summary.failed++; break;
      case 'not_applicable': break;
    }
  }
  log.info('bot legacy session store migration completed', { ...summary });
  return summary;
}
