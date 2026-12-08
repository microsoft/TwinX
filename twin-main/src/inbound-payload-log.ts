// Durable inbound-payload archive (issue #54).
//
// Append-only JSONL log of every inbound Teams `message` activity, written to
// `<dataDir>/inbound-payloads/inbound-<YYYYMMDD>.jsonl`. This is the permanent
// successor to the throwaway `inbound-debug #54` probe: it captures the FULL
// raw activity (the relay already forwards a JSON-clone, so there are no
// non-serializable handles) plus the parsed result, so we can confirm wire
// shapes for future inbound-parsing work without re-instrumenting the service.
//
// Best-effort: never throws, never blocks the turn. One file per UTC day.
//
// Privacy: these are the owner's own inbound messages, archived locally on the
// owner's machine in the per-bot data dir — same trust boundary as twin.db and
// the JSONL logs. Image/file *bytes* are never stored (Teams only sends
// contentUrls, not bytes). Retention/rotation is left to the owner.

import { appendFile, mkdir } from 'node:fs/promises';
import { join } from 'node:path';

import { REPO_DATA_DIR } from './config.js';
import { getLogger } from './log.js';
import type { ParsedInbound } from './teams-inbound.js';

const log = getLogger('inbound-payload-log');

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
