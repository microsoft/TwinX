// Copyright (c) Microsoft Corporation.
// Licensed under the MIT License.

// Opt-in diagnostics for Teams message parsing. Daily files contain unredacted
// activities and parse summaries. Expiry runs even when capture is off.

import { appendFile, lstat, mkdir, readdir, unlink } from 'node:fs/promises';
import { join } from 'node:path';

import { REPO_DATA_DIR } from './config.js';
import { getLogger } from './log.js';
import type { ParsedInbound } from './teams-inbound.js';

const log = getLogger('inbound-payload-log');

export async function pruneInboundPayloads(dataDir: string): Promise<void> {
  const dir = join(dataDir, 'inbound-payloads');
  const cutoff = new Date(Date.now() - 14 * 86_400_000).toISOString().slice(0, 10);
  try {
    // Neither the bot directory nor its archive may redirect cleanup through a link.
    if (!(await lstat(dataDir)).isDirectory() || !(await lstat(dir)).isDirectory()) return;
    for (const entry of await readdir(dir, { withFileTypes: true })) {
      if (!entry.isFile()) continue;
      const match = /^inbound-(\d{4})(\d{2})(\d{2})\.jsonl$/.exec(entry.name);
      if (!match || match[1] === '0000') continue;
      const day = `${match[1]}-${match[2]}-${match[3]}`;
      const date = Date.parse(day);
      // Date.parse normalizes some impossible dates, such as February 30.
      if (day >= cutoff || !Number.isFinite(date) || new Date(date).toISOString().slice(0, 10) !== day) continue;
      try {
        const file = join(dir, entry.name);
        const stat = await lstat(file);
        if (stat.isFile() && stat.nlink === 1) await unlink(file);
      } catch (err) {
        if ((err as NodeJS.ErrnoException).code !== 'ENOENT') {
          log.warn('inbound payload expiry failed', { err: (err as Error).message });
        }
      }
    }
  } catch (err) {
    if ((err as NodeJS.ErrnoException).code !== 'ENOENT') {
      log.warn('inbound payload scan failed', { err: (err as Error).message });
    }
  }
}

function dirForToday(): { dir: string; file: string } {
  const d = new Date();
  const yyyy = d.getUTCFullYear();
  const mm = String(d.getUTCMonth() + 1).padStart(2, '0');
  const dd = String(d.getUTCDate()).padStart(2, '0');
  const dir = join(REPO_DATA_DIR, 'inbound-payloads');
  return { dir, file: join(dir, `inbound-${yyyy}${mm}${dd}.jsonl`) };
}

interface InboundPayloadRecord {
  ts: string;
  conversationId?: string;
  activityId?: string;
  activityType?: string;
  from?: { id?: string; name?: string; aadObjectId?: string };
  /** Compact view of what the parser recovered from the raw activity. */
  parsed?: {
    cleanTextLen: number;
    mentions: number;
    hasQuoted: boolean;
    links: number;
    attachments: number;
    hasValue: boolean;
  };
  /** The full raw Bot Framework activity as forwarded by the relay. */
  activity: unknown;
}

/**
 * Append one inbound message activity to today's archive. Fire-and-forget —
 * callers should NOT await this on the hot path; it swallows all errors.
 */
export function recordInboundPayload(
  activity: Record<string, unknown>,
  parsed?: ParsedInbound,
): void {
  if (process.env.TWIN_LOG_INBOUND_PAYLOADS !== '1') return;
  void writeRecord(activity, parsed).catch((err) => {
    log.warn('inbound payload write failed', { err: (err as Error).message });
  });
}

async function writeRecord(
  activity: Record<string, unknown>,
  parsed?: ParsedInbound,
): Promise<void> {
  const from = activity.from as { id?: string; name?: string; aadObjectId?: string } | undefined;
  const conv = activity.conversation as { id?: string } | undefined;
  const record: InboundPayloadRecord = {
    ts: new Date().toISOString(),
    conversationId: conv?.id,
    activityId: typeof activity.id === 'string' ? activity.id : undefined,
    activityType: typeof activity.type === 'string' ? activity.type : undefined,
    from: from
      ? { id: from.id, name: from.name, aadObjectId: from.aadObjectId }
      : undefined,
    parsed: parsed
      ? {
          cleanTextLen: parsed.cleanText.length,
          mentions: parsed.mentions.length,
          hasQuoted: !!parsed.quoted,
          links: parsed.links?.length ?? 0,
          attachments: parsed.attachments?.length ?? 0,
          hasValue: parsed.hasValue,
        }
      : undefined,
    activity,
  };
  const { dir, file } = dirForToday();
  await mkdir(dir, { recursive: true });
  await appendFile(file, JSON.stringify(record) + '\n', 'utf8');
}
