// Copyright (c) Microsoft Corporation.
// Licensed under the MIT License.

import { randomUUID } from 'node:crypto';
import { mkdir, readFile, readdir, rename, rm, writeFile } from 'node:fs/promises';
import { dirname, join, relative } from 'node:path';
import { getLogger } from '../log.js';
import type { LocalHistoryMessage, LocalHistoryThread } from './local-history.js';

const log = getLogger('local-history-files');

/** Rebuildable conversation transcripts for native file search and reading. */
export class LocalHistoryFiles {
  private readonly dirty = new Set<string>();
  private writing?: Promise<number>;
  private timer?: ReturnType<typeof setTimeout>;
  private revision = 0;
  private stopped = false;
  private failure?: Error;
  private recovered = false;
  private readonly knownFiles = new Set<string>();
  private readonly locations = new Map<string, string>();

  constructor(
    readonly directory: string,
    private readonly messages: (conversationId: string) => LocalHistoryMessage[],
    private readonly thread: (conversationId: string) => LocalHistoryThread | undefined,
    existingThreads: readonly string[] = [],
  ) {
    for (const id of existingThreads) {
      const file = this.file(id);
      if (file) {
        this.knownFiles.add(relative(directory, file));
        this.locations.set(id, file);
      }
    }
  }

  file(conversationId: string): string | undefined {
    return this.thread(conversationId)?.threadFile;
  }

  changed(conversationId: string): void {
    if (this.stopped) return;
    this.revision++;
    this.dirty.add(conversationId);
    // Called inside SQLite triggers: resolve scope only after the write finishes.
    if (!this.timer) {
      this.timer = setTimeout(() => {
        this.timer = undefined;
        void this.flush().catch(error => log.error('transcript export failed', { error: String(error) }));
      }, 25);
      this.timer.unref();
    }
  }

  private async verifyIdentity(file: string, conversationId: string): Promise<void> {
    let existing: string;
    try { existing = await readFile(file, 'utf8'); }
    catch (error) {
      if (error instanceof Error && 'code' in error && error.code === 'ENOENT') return;
      throw error;
    }
    if (/^# [^\n]*\n\nConversation ID: `([^`\n]+)`\n/.exec(existing)?.[1] !== conversationId)
      throw new Error(`Transcript filename collision at ${file}; refusing to replace another thread.`);
  }

  async flush(): Promise<number> {
    if (this.timer) { clearTimeout(this.timer); this.timer = undefined; }
    if (this.writing) return this.writing;
    if (!this.dirty.size && this.recovered) {
      if (this.failure) throw this.failure;
      return this.revision;
    }
    const write = async () => {
      await mkdir(this.directory, { recursive: true, mode: 0o700 });
      if (!this.recovered) {
        const reconcile = async (directory: string, depth: number): Promise<void> => {
          for (const entry of await readdir(directory, { withFileTypes: true })) {
            const file = join(directory, entry.name);
            if (entry.isFile() && /^(?:[a-f0-9]{64}\.(?:md|txt)|\d{8}T\d{6}Z_[a-f0-9]{12}\.md)$/.test(entry.name)
              && !this.knownFiles.has(relative(this.directory, file))) {
              await rm(file);
            } else if (entry.isDirectory() && (depth === 0 && ['channels', 'chats', 'test-chats'].includes(entry.name)
              || depth === 1 && /^[a-f0-9]{64}$/.test(entry.name)
              || depth === 2 && /^\d{4}-(?:0[1-9]|1[0-2])$/.test(entry.name))) {
              await reconcile(file, depth + 1);
            }
          }
        };
        await reconcile(this.directory, 0);
        this.recovered = true;
      }
      while (this.dirty.size) {
        const id = this.dirty.values().next().value!;
        this.dirty.delete(id);
        let temporary: string | undefined;
        try {
          const thread = this.thread(id);
          const target = thread?.threadFile;
          const previous = this.locations.get(id);
          if (!thread || !target) {
            if (previous) {
              await this.verifyIdentity(previous, id);
              await rm(previous, { force: true });
            }
            this.locations.delete(id);
            log.warn('transcript has no verified chat or channel scope', { conversationId: id });
            continue;
          }
          this.knownFiles.add(relative(this.directory, target));
          temporary = `${target}.${randomUUID()}.tmp`;
          const messages = this.messages(id);
          await this.verifyIdentity(target, id);
          if (previous && previous !== target) await this.verifyIdentity(previous, id);
          if (!messages.length) {
            await rm(target, { force: true });
            if (previous && previous !== target) await rm(previous, { force: true });
            this.locations.delete(id);
            continue;
          }
          await mkdir(dirname(target), { recursive: true, mode: 0o700 });
          const label = (text: string) => text.replace(/[\r\n]+/g, ' ').replace(/[\\`*_[\]]/g, '\\$&');
          const header = `# ${label(thread.title)}\n\nConversation ID: \`${id}\`\n`
            + `\nRecorded start: ${new Date(thread.startedAt).toISOString()} (${thread.startTimeSource})\n`
            + `\nLast updated: ${new Date(messages.reduce((latest, message) => Math.max(latest, message.ts), 0)).toISOString()}\n`
            + (thread.sourceUrl ? `\nSource: [Open Teams thread](${thread.sourceUrl})\n` : '');
          const body = messages.map(message =>
            `## ${new Date(message.ts).toISOString()} | ${label(message.actorName ?? message.actorKind)}\n\n`
            + `Author type: ${message.actorKind}\n\n`
            + (message.actorId ? `Author ID: \`${message.actorId}\`\n\n` : '')
            + `Message ID: \`${message.messageId ?? message.id}\`\n\nEvent ID: \`${message.id}\`\n\n`
            + `${message.text}\n\n---\n`).join('\n');
          await writeFile(temporary, `${header}\n${body}`, { flag: 'wx', mode: 0o600 });
          await rename(temporary, target);
          if (previous && previous !== target) await rm(previous, { force: true });
          this.locations.set(id, target);
        } catch (error) {
          this.dirty.add(id);
          throw error;
        } finally { if (temporary) await rm(temporary, { force: true }); }
      }
      this.failure = undefined;
      return this.revision;
    };
    this.writing = write();
    try { return await this.writing; }
    catch (error) {
      this.failure = error instanceof Error ? error : new Error(String(error));
      throw error;
    } finally { this.writing = undefined; }
  }

  async close(): Promise<void> {
    this.stopped = true;
    await this.flush();
  }
}
