// Copyright (c) Microsoft Corporation.
// Licensed under the MIT License.

// Boot-time repair for orphaned `tool_use` blocks in Copilot SDK session
// transcripts.
//
// Background
// ----------
// The Copilot CLI persists every SDK event for a session to
// `~/.copilot/session-state/<sessionId>/events.jsonl`. When twin-main
// resumes a session, the SDK rebuilds the Anthropic-format message array
// from this file and replays it back to the model.
//
// The Anthropic message protocol requires that every `tool_use` block in
// an assistant message be followed immediately by a matching `tool_result`
// block in the next user message. If that pairing is broken, every
// subsequent model call 400s with:
//
//   messages.<N>: `tool_use` ids were found without `tool_result` blocks
//   immediately after: <toolu_id>
//
// Two production scenarios produce this state:
//
//   1. **Worker restart mid-tool.** A long-running in-process tool (most
//      commonly `get_sub_agent_status` blocking for up to 60 s) was
//      executing when twin-main was killed. The `tool.execution_start`
//      and the originating `assistant.message` are persisted to the
//      JSONL; the matching `tool.execution_complete` never lands because
//      the handler's promise died with the process.
//
//   2. **SDK turn race.** A tool with `waitMs` > the SDK's internal turn
//      budget (~60 s) blocks long enough that the agent loop advances
//      to the next turn before the result returns. The late result is
//      appended AFTER the next `assistant.message`. On reconstruction
//      the tool_use is no longer immediately followed by a tool_result.
//
// Both scenarios are detected by walking the JSONL in file order and
// looking for `assistant.message` events with `toolRequests` whose
// `toolCallId`s aren't matched by a `tool.execution_complete` BEFORE the
// next `assistant.message`. The repair injects a synthetic
// `tool.execution_complete` (success:false, explanatory `result.content`)
// at the right position, and — if a late real completion exists later
// in the file — drops it to avoid duplicate tool_result blocks.
//
// Safety
// ------
// - Only touch sessions twin-main owns (enumerated by SessionsRepo +
//   TestChatsRepo). Foreign sessions (e.g. the user's own Copilot CLI
//   chats) live in the same directory and must not be modified.
// - Backup `events.jsonl` to a unique `events.jsonl.bak.<unix-ts>.<uuid>` before every
//   write, then prune older backups to a bounded retention cap (best-effort;
//   pruning errors never block recovery or touch `events.jsonl`).
// - Skip if there's nothing to repair so a healthy session pays no IO
//   cost beyond a single read (still pruning excess legacy `.bak.*` files).
// - Best-effort: any IO or parse error is logged at WARN and the session
//   is left untouched.

import { promises as fs, type BigIntStats, type Stats } from 'node:fs';
import type { FileHandle } from 'node:fs/promises';
import { createHash, randomUUID } from 'node:crypto';
import { homedir } from 'node:os';
import { join, resolve } from 'node:path';
import { pipeline } from 'node:stream/promises';
import type { Readable, Writable } from 'node:stream';
import type { Logger } from '../log.js';
import { isPidAlive } from './sdk-session-locks.js';

/** A minimal shape of one event line in events.jsonl. We don't try to
 *  schema-validate every Copilot SDK event — we only care about a few
 *  field paths (type, data.toolCallId, data.toolRequests, etc.) and pass
 *  every other field through untouched. */
interface SdkEvent {
  type: string;
  data?: {
    toolCallId?: string;
    toolName?: string;
    toolRequests?: Array<{ toolCallId: string; name: string }>;
    messageId?: string;
    model?: string;
    interactionId?: string;
    turnId?: string;
    success?: boolean;
    result?: { content?: string };
  } & Record<string, unknown>;
  id?: string;
  timestamp?: string;
  parentId?: string | null;
  [k: string]: unknown;
}

interface OpenToolInfo {
  toolName: string;
  /** Carried onto the synthetic completion so the SDK / UI can associate
   *  it with the originating turn. */
  model?: string;
  interactionId?: string;
  turnId?: string;
  /** When the orphan was first observed (the originating assistant.message
   *  timestamp). */
  ts?: string;
}

export type OrphanKind =
  /** A new assistant.message arrived before this tool_use was completed.
   *  The synthetic was injected at the next-assistant position. */
  | 'missing-completion-before-next-turn'
  /** A user.message arrived (e.g. the user sent another Teams reply while
   *  a long-running tool was still executing) before the tool_use was
   *  completed. The synthetic must be injected BEFORE that user.message
   *  so that the rebuilt Anthropic message array still has the
   *  tool_result immediately after the tool_use. */
  | 'missing-completion-before-user-message'
  /** The session ended with this tool_use never matched by a completion.
   *  The synthetic was appended at end-of-stream. */
  | 'open-at-eof'
  /** A real `tool.execution_complete` for a callId we already synthesized
   *  was found later in the file and dropped to keep the message array
   *  well-formed. */
  | 'late-real-completion-dropped';

export interface OrphanRepairRecord {
  callId: string;
  toolName?: string;
  kind: OrphanKind;
  /** Timestamp of the originating assistant.message (for the inject kinds)
   *  or of the late completion (for the drop kind). */
  originalTs?: string;
}

export interface TranscriptRepairResult {
  /** Path to the session's events.jsonl that was inspected. */
  filePath: string;
  /** True if the file was rewritten. */
  changed: boolean;
  /** Events inspected; may be partial when scanning fails. */
  eventsRead: number;
  /** Total events written back (changed === false ⇒ same as eventsRead). */
  eventsWritten: number;
  /** What we did, in order. */
  repairs: OrphanRepairRecord[];
  /** Path to the backup we wrote before rewriting. Undefined when
   *  changed === false. */
  backupPath?: string;
  /** Observed byte size of `events.jsonl` when stat succeeded. */
  fileSizeBytes?: number;
  /** Number of stale `events.jsonl.bak.*` files removed by bounded retention. */
  prunedBackups?: number;
  /** Whether the read-only scan read the full file, only newly appended tail
   *  bytes after a verified prefix, or verified a cached clean prefix with no
   *  appended bytes. */
  scanMode?: 'full' | 'incremental' | 'cached';
  /** True when a previously verified clean prefix was reused instead of
   *  rescanning from byte 0 (`scanMode === 'incremental' || 'cached'`). */
  incremental?: boolean;
  /** Total transcript bytes read during the read-only verification pass. */
  bytesScanned?: number;
  /** Set when the repair was skipped for a structural reason
   *  (e.g. file missing). */
  skipped?: 'file-missing' | 'empty-file' | 'parse-error' | 'in-use'
    | 'resource-limit' | 'source-changed' | 'io-error' | 'aborted';
}

export interface TranscriptRepairOptions {
  /** Maximum number of valid `events.jsonl.bak.*` files to retain in the
   *  session directory (default: DEFAULT_MAX_TRANSCRIPT_BACKUPS). When a
   *  repair writes a new backup, that backup is always retained (minimum 1). */
  maxBackups?: number;
  /** File size threshold in bytes above which a structured large-transcript
   *  warning is logged (default: LARGE_TRANSCRIPT_WARN_BYTES). */
  largeTranscriptWarnBytes?: number;
  /** Optional AbortSignal to cancel an in-flight transcript scan promptly. */
  signal?: AbortSignal;
}

export const DEFAULT_MAX_TRANSCRIPT_BACKUPS = 2;
export const LARGE_TRANSCRIPT_WARN_BYTES = 256 * 1024 * 1024;
export const SCAN_HIGH_WATER_MARK = 1024 * 1024;
export const VERIFIED_PREFIX_ANCHOR_BYTES = 4096;
export const MAX_VERIFIED_PREFIX_CACHE_ENTRIES = 256;

const BACKUP_PREFIX = 'events.jsonl.bak.';
const BACKUP_TS_PATTERN = /^events\.jsonl\.bak\.(\d+)(?:\.|$)/;
const MAX_LINE_BYTES = 64 * 1024 * 1024;
const MAX_REPAIR_RECORDS = 10_000;
const MAX_METADATA_CHARS = 8 * 1024 * 1024;
const activeRepairs = new Set<string>();

interface VerifiedPrefixEntry {
  dev: bigint;
  ino: bigint;
  verifiedBytes: number;
  mtimeNs: bigint;
  ctimeNs: bigint;
  eventsRead: number;
  headHash: string;
  tailHash: string;
  midHash?: string;
}

const verifiedPrefixCache = new Map<string, VerifiedPrefixEntry>();

function getCachedPrefix(key: string): VerifiedPrefixEntry | undefined {
  const entry = verifiedPrefixCache.get(key);
  if (!entry) return undefined;
  verifiedPrefixCache.delete(key);
  verifiedPrefixCache.set(key, entry);
  return entry;
}

function setCachedPrefix(key: string, entry: VerifiedPrefixEntry): void {
  verifiedPrefixCache.delete(key);
  verifiedPrefixCache.set(key, entry);
  while (verifiedPrefixCache.size > MAX_VERIFIED_PREFIX_CACHE_ENTRIES) {
    const oldest = verifiedPrefixCache.keys().next().value;
    if (oldest === undefined) break;
    verifiedPrefixCache.delete(oldest);
  }
}

class RepairSkipped extends Error {
  constructor(readonly reason: NonNullable<TranscriptRepairResult['skipped']>, message: string) {
    super(message);
  }
}

function throwIfAborted(signal?: AbortSignal): void {
  if (signal?.aborted) {
    throw new RepairSkipped('aborted', 'Transcript scan aborted');
  }
}

/**
 * Build the synthetic event we inject in place of a missing
 * `tool.execution_complete`. We copy `model` / `interactionId` / `turnId`
 * from the originating assistant.message so any code that joins on those
 * fields (UI timelines, telemetry) stays coherent.
 */
function makeSyntheticCompletion(callId: string, info: OpenToolInfo): SdkEvent {
  return {
    type: 'tool.execution_complete',
    data: {
      toolCallId: callId,
      toolName: info.toolName,
      model: info.model,
      interactionId: info.interactionId,
      turnId: info.turnId,
      success: false,
      result: {
        content:
          '[twin-recover] tool result lost — the original result was not recorded before a later conversation boundary or session end ' +
          '(likely cause: twin-main restarted mid-tool, or an SDK turn raced ahead of a long-blocking handler). ' +
          'The execution outcome is unknown; actions may already have occurred. If the tool was something stateful ' +
          '(a file write, external API call, etc.), reconcile its actual status and effects before retrying.',
      },
      toolTelemetry: {},
      _twinRecover: true,
    },
    id: randomUUID(),
    timestamp: new Date().toISOString(),
    parentId: null,
  };
}

/**
 * Walk events in file order and return a NEW array with synthetic
 * completions injected and late real completions dropped. Pure function
 * (no IO). Single pass, O(N).
 */
export function repairEvents(events: SdkEvent[]): {
  events: SdkEvent[];
  repairs: OrphanRepairRecord[];
} {
  const repair = new TranscriptRepair();
  const out: SdkEvent[] = [];
  const push = (repaired: SdkEvent) => { out.push(repaired); };
  for (const event of events) repair.process(event, push);
  repair.finish(push);
  return { events: out, repairs: repair.repairs };
}

class TranscriptRepair {
  readonly repairs: OrphanRepairRecord[] = [];
  private readonly openTools = new Map<string, OpenToolInfo>();
  private readonly synthesizedCallIds = new Set<string>();
  private openChars = 0;
  private repairChars = 0;

  constructor(private readonly bounded = false) {}

  isCleanInitialState(): boolean {
    return this.openTools.size === 0
      && this.synthesizedCallIds.size === 0
      && this.repairs.length === 0;
  }

  private checkBounds(): void {
    if (this.bounded && (
      this.openTools.size > MAX_REPAIR_RECORDS ||
      this.repairs.length > MAX_REPAIR_RECORDS ||
      this.openChars + this.repairChars > MAX_METADATA_CHARS
    )) {
      throw new RepairSkipped('resource-limit', 'Transcript repair metadata exceeds its bounded recovery limit');
    }
  }

  private record(record: OrphanRepairRecord): void {
    this.repairs.push(record);
    this.repairChars += JSON.stringify(record).length + record.callId.length;
    this.checkBounds();
  }

  private flush(kind: OrphanKind, emit?: (event: SdkEvent) => void): void {
    for (const [callId, info] of this.openTools) {
      this.openTools.delete(callId);
      this.openChars -= JSON.stringify([callId, info]).length;
      this.record({ callId, toolName: info.toolName, kind, originalTs: info.ts });
      this.synthesizedCallIds.add(callId);
      if (emit) emit(makeSyntheticCompletion(callId, info));
    }
  }

  process(event: SdkEvent, emit?: (event: SdkEvent) => void): void {
    if (
      event.type === 'assistant.message' &&
      Array.isArray(event.data?.toolRequests) &&
      (event.data?.toolRequests?.length ?? 0) > 0
    ) {
      // Any tool_use blocks from a PREVIOUS assistant.message that never
      // got a completion are orphans relative to THIS new assistant turn.
      // Inject synthetics right before we emit the new assistant.message —
      // this places the tool_result in the user-message slot immediately
      // after the originating tool_use, which is exactly what Anthropic's
      // reconstructor expects.
      this.flush('missing-completion-before-next-turn', emit);

      emit?.(event);

      for (const tr of event.data!.toolRequests!) {
        const previous = this.openTools.get(tr.toolCallId);
        if (previous) this.openChars -= JSON.stringify([tr.toolCallId, previous]).length;
        const info: OpenToolInfo = {
          toolName: tr.name,
          model: event.data?.model,
          interactionId: event.data?.interactionId,
          turnId: event.data?.turnId,
          ts: event.timestamp,
        };
        this.openTools.set(tr.toolCallId, info);
        this.openChars += JSON.stringify([tr.toolCallId, info]).length;
        this.checkBounds();
      }
      return;
    }

    // A `user.message` event reconstructs to a user-role Anthropic
    // message containing the user's text (no tool_result blocks). If we
    // have open tool_uses from a prior assistant.message and let this
    // user.message through first, the wire-format ordering becomes
    // (assistant tool_use) -> (user text) -> (user tool_result), which
    // Anthropic rejects with "tool_use without tool_result blocks
    // immediately after". This happens in production when the user
    // sends another Teams message while a long-running tool (most often
    // `get_sub_agent_status`) is still executing -- the SDK persists
    // the new user.message to the JSONL, the worker is later restarted,
    // the original tool's promise dies, and the next boot-time repair
    // pass (which only flushed at the next assistant.message) puts the
    // synthetic in the wrong place.
    //
    // Fix: flush open tool_uses as synthetic completions BEFORE we emit
    // the user.message. The wire format then becomes
    // (assistant tool_use) -> (user tool_result) -> (user text) which
    // Anthropic accepts.
    if (event.type === 'user.message' && this.openTools.size > 0) {
      this.flush('missing-completion-before-user-message', emit);
      emit?.(event);
      return;
    }

    if (event.type === 'tool.execution_complete' && event.data?.toolCallId) {
      const callId = event.data.toolCallId;
      const info = this.openTools.get(callId);
      if (info) {
        this.openTools.delete(callId);
        this.openChars -= JSON.stringify([callId, info]).length;
        emit?.(event);
        return;
      }
      if (this.synthesizedCallIds.has(callId)) {
        // Late real completion for a tool we already synthesized. Drop
        // it — otherwise the rebuilt message array would have two
        // tool_result blocks for the same id, which Anthropic also
        // rejects.
        this.record({
          callId,
          kind: 'late-real-completion-dropped',
          originalTs: event.timestamp,
        });
        return;
      }
      // Completion for a callId we never saw requested. Pass through —
      // this can happen for sub-agent / hook events that the SDK emits
      // outside the assistant.message flow.
      emit?.(event);
      return;
    }

    emit?.(event);
  }

  // Anything still open at end-of-stream: tool started, worker died.
  // Append synthetics at EOF so that when the SDK resumes the session and
  // the next user.message arrives, the reconstructed prompt has a
  // tool_result for every tool_use.
  finish(emit?: (event: SdkEvent) => void): void {
    this.flush('open-at-eof', emit);
  }
}

function sha256Hex(buf: Buffer): string {
  return createHash('sha256').update(buf).digest('hex');
}

async function readExact(fh: FileHandle, length: number, position: number): Promise<Buffer | null> {
  const buf = Buffer.allocUnsafe(length);
  let offset = 0;
  while (offset < length) {
    const { bytesRead } = await fh.read(buf, offset, length - offset, position + offset);
    if (bytesRead === 0) return null;
    offset += bytesRead;
  }
  return buf;
}

interface PrefixAnchors {
  headHash: string;
  tailHash: string;
  midHash?: string;
}

async function readPrefixAnchors(
  fh: FileHandle,
  verifiedBytes: number,
  signal?: AbortSignal,
): Promise<PrefixAnchors | null> {
  throwIfAborted(signal);
  if (verifiedBytes <= 0) return null;
  const headLen = Math.min(VERIFIED_PREFIX_ANCHOR_BYTES, verifiedBytes);
  const headBuf = await readExact(fh, headLen, 0);
  if (!headBuf) return null;
  throwIfAborted(signal);

  let tailBuf: Buffer;
  if (verifiedBytes <= VERIFIED_PREFIX_ANCHOR_BYTES) {
    tailBuf = headBuf;
  } else {
    const tailRead = await readExact(
      fh,
      VERIFIED_PREFIX_ANCHOR_BYTES,
      verifiedBytes - VERIFIED_PREFIX_ANCHOR_BYTES,
    );
    if (!tailRead) return null;
    tailBuf = tailRead;
  }
  if (tailBuf[tailBuf.length - 1] !== 10) return null;

  const headHash = sha256Hex(headBuf);
  const tailHash = tailBuf === headBuf ? headHash : sha256Hex(tailBuf);

  let midHash: string | undefined;
  if (verifiedBytes > VERIFIED_PREFIX_ANCHOR_BYTES * 2) {
    throwIfAborted(signal);
    const midOffset = Math.floor((verifiedBytes - VERIFIED_PREFIX_ANCHOR_BYTES) / 2);
    const midBuf = await readExact(fh, VERIFIED_PREFIX_ANCHOR_BYTES, midOffset);
    if (!midBuf) return null;
    midHash = sha256Hex(midBuf);
  }
  return { headHash, tailHash, midHash };
}

async function verifyCachedPrefix(
  filePath: string,
  snapshot: BigIntStats,
  entry: VerifiedPrefixEntry,
  signal?: AbortSignal,
): Promise<boolean> {
  throwIfAborted(signal);
  const size = Number(snapshot.size);
  if (snapshot.dev !== entry.dev || snapshot.ino !== entry.ino) return false;
  if (entry.verifiedBytes <= 0 || size < entry.verifiedBytes) return false;
  if (size === entry.verifiedBytes
    && (snapshot.mtimeNs !== entry.mtimeNs || snapshot.ctimeNs !== entry.ctimeNs)) {
    return false;
  }
  const fh = await fs.open(filePath, 'r');
  try {
    throwIfAborted(signal);
    if (!sameFile(snapshot, await fh.stat({ bigint: true }))) return false;
    const anchors = await readPrefixAnchors(fh, entry.verifiedBytes, signal);
    if (!anchors) return false;
    return anchors.headHash === entry.headHash
      && anchors.tailHash === entry.tailHash
      && anchors.midHash === entry.midHash;
  } finally {
    await fh.close();
  }
}

async function captureVerifiedPrefix(
  filePath: string,
  snapshot: BigIntStats,
  eventsRead: number,
  signal?: AbortSignal,
): Promise<VerifiedPrefixEntry | null> {
  const verifiedBytes = Number(snapshot.size);
  if (verifiedBytes <= 0) return null;
  const fh = await fs.open(filePath, 'r');
  try {
    throwIfAborted(signal);
    if (!sameFile(snapshot, await fh.stat({ bigint: true }))) return null;
    const anchors = await readPrefixAnchors(fh, verifiedBytes, signal);
    if (!anchors) return null;
    if (!sameFile(snapshot, await fh.stat({ bigint: true }))) return null;
    return {
      dev: snapshot.dev,
      ino: snapshot.ino,
      verifiedBytes,
      mtimeNs: snapshot.mtimeNs,
      ctimeNs: snapshot.ctimeNs,
      eventsRead,
      headHash: anchors.headHash,
      tailHash: anchors.tailHash,
      midHash: anchors.midHash,
    };
  } finally {
    await fh.close();
  }
}

function parseEventLine(line: Buffer, lineNo: number): SdkEvent | null {
  if (line.length === 1 && line[0] === 10) return null;
  const text = line.toString('utf8');
  try {
    const parsed: unknown = JSON.parse(text);
    if (!parsed || typeof parsed !== 'object' || !('type' in parsed) || typeof parsed.type !== 'string') {
      throw new Error('Invalid SDK event');
    }
    return parsed as SdkEvent;
  } catch {
    throw new RepairSkipped('parse-error', `Malformed SDK event at line ${lineNo}`);
  }
}

interface ReadOnlyScanResult {
  eventsRead: number;
  repairs: OrphanRepairRecord[];
  digest: string;
  bytesRead: number;
  endsWithNewline: boolean;
  isClean: boolean;
}

async function scanTranscriptReadOnly(
  filePath: string,
  opts: { startOffset: number; computeDigest: boolean; signal?: AbortSignal },
): Promise<ReadOnlyScanResult> {
  const { startOffset, computeDigest, signal } = opts;
  throwIfAborted(signal);
  const hash = computeDigest ? createHash('sha256') : undefined;
  const repair = new TranscriptRepair(true);
  let eventsRead = 0;
  let lineNo = 0;
  let bytesRead = 0;
  let endsWithNewline = true;
  let fragments: Buffer[] = [];
  let pendingLength = 0;

  const handleLine = (line: Buffer): void => {
    lineNo++;
    if ((lineNo & 63) === 0) throwIfAborted(signal);
    const event = parseEventLine(line, lineNo);
    if (!event) return;
    eventsRead++;
    repair.process(event);
  };

  let fh: FileHandle | undefined;
  let stream: Readable | undefined;
  const onAbort = () => { stream?.destroy(); };
  try {
    fh = await fs.open(filePath, 'r');
    throwIfAborted(signal);
    stream = fh.createReadStream({
      highWaterMark: SCAN_HIGH_WATER_MARK,
      autoClose: false,
      ...(startOffset > 0 ? { start: startOffset } : {}),
    });
    if (signal) {
      if (signal.aborted) {
        stream.destroy();
        throw new RepairSkipped('aborted', 'Transcript scan aborted');
      }
      signal.addEventListener('abort', onAbort, { once: true });
    }
    for await (const rawChunk of stream) {
      throwIfAborted(signal);
      const chunk = Buffer.isBuffer(rawChunk) ? rawChunk : Buffer.from(rawChunk);
      bytesRead += chunk.length;
      if (chunk.length > 0) endsWithNewline = chunk[chunk.length - 1] === 10;
      if (hash) hash.update(chunk);
      let start = 0;
      while (start < chunk.length) {
        const newline = chunk.indexOf(10, start);
        const end = newline === -1 ? chunk.length : newline + 1;
        if (fragments.length === 0 && newline !== -1) {
          const line = chunk.subarray(start, end);
          if (line.length > MAX_LINE_BYTES) {
            throw new RepairSkipped('resource-limit', 'Transcript record exceeds the 64 MiB recovery limit');
          }
          handleLine(line);
        } else {
          const fragment = chunk.subarray(start, end);
          pendingLength += fragment.length;
          if (pendingLength > MAX_LINE_BYTES) {
            throw new RepairSkipped('resource-limit', 'Transcript record exceeds the 64 MiB recovery limit');
          }
          fragments.push(fragment);
          if (newline !== -1) {
            const line = fragments.length === 1 ? fragments[0] : Buffer.concat(fragments, pendingLength);
            fragments = [];
            pendingLength = 0;
            handleLine(line);
          }
        }
        start = end;
      }
    }
    throwIfAborted(signal);
    if (pendingLength > 0) {
      handleLine(fragments.length === 1 ? fragments[0] : Buffer.concat(fragments, pendingLength));
    }
    repair.finish();
    return {
      eventsRead,
      repairs: repair.repairs,
      digest: hash ? hash.digest('hex') : '',
      bytesRead,
      endsWithNewline,
      isClean: repair.isCleanInitialState(),
    };
  } catch (err) {
    if (signal?.aborted) throw new RepairSkipped('aborted', 'Transcript scan aborted');
    throw err;
  } finally {
    signal?.removeEventListener('abort', onAbort);
    if (stream && !stream.destroyed) stream.destroy();
    if (fh) await fh.close();
  }
}

async function scanTranscriptRewrite(
  filePath: string,
  rewrite: { output: Writable; backup: FileHandle },
  signal?: AbortSignal,
): Promise<{ eventsRead: number; eventsWritten: number; repairs: OrphanRepairRecord[]; digest: string }> {
  throwIfAborted(signal);
  const hash = createHash('sha256');
  const repair = new TranscriptRepair(true);
  let eventsRead = 0;
  let eventsWritten = 0;
  let fh: FileHandle | undefined;
  let stream: Readable | undefined;
  const onAbort = () => { stream?.destroy(); };
  try {
    fh = await fs.open(filePath, 'r');
    throwIfAborted(signal);
    stream = fh.createReadStream({ highWaterMark: SCAN_HIGH_WATER_MARK, autoClose: false });
    if (signal) {
      if (signal.aborted) {
        stream.destroy();
        throw new RepairSkipped('aborted', 'Transcript scan aborted');
      }
      signal.addEventListener('abort', onAbort, { once: true });
    }
    const readStream = stream;
    async function* output(): AsyncGenerator<Buffer> {
      let lineNo = 0;
      let endsWithNewline = true;
      let fragments: Buffer[] = [];
      let pendingLength = 0;
      const handleLine = function* (line: Buffer): Generator<Buffer> {
        lineNo++;
        if ((lineNo & 63) === 0) throwIfAborted(signal);
        const event = parseEventLine(line, lineNo);
        if (!event) {
          endsWithNewline = true;
          yield line;
          return;
        }
        eventsRead++;
        const emitted: SdkEvent[] = [];
        repair.process(event, (repaired) => emitted.push(repaired));
        for (const repaired of emitted) {
          eventsWritten++;
          if (repaired === event) {
            endsWithNewline = line[line.length - 1] === 10;
            yield line;
          } else {
            endsWithNewline = true;
            yield Buffer.from(`${JSON.stringify(repaired)}\n`);
          }
        }
      };
      for await (const rawChunk of readStream) {
        throwIfAborted(signal);
        const chunk = Buffer.isBuffer(rawChunk) ? rawChunk : Buffer.from(rawChunk);
        hash.update(chunk);
        await rewrite.backup.writeFile(chunk);
        let start = 0;
        while (start < chunk.length) {
          const newline = chunk.indexOf(10, start);
          const end = newline === -1 ? chunk.length : newline + 1;
          if (fragments.length === 0 && newline !== -1) {
            const line = chunk.subarray(start, end);
            if (line.length > MAX_LINE_BYTES) {
              throw new RepairSkipped('resource-limit', 'Transcript record exceeds the 64 MiB recovery limit');
            }
            yield* handleLine(line);
          } else {
            const fragment = chunk.subarray(start, end);
            pendingLength += fragment.length;
            if (pendingLength > MAX_LINE_BYTES) {
              throw new RepairSkipped('resource-limit', 'Transcript record exceeds the 64 MiB recovery limit');
            }
            fragments.push(fragment);
            if (newline !== -1) {
              const line = fragments.length === 1 ? fragments[0] : Buffer.concat(fragments, pendingLength);
              fragments = [];
              pendingLength = 0;
              yield* handleLine(line);
            }
          }
          start = end;
        }
      }
      throwIfAborted(signal);
      if (pendingLength > 0) {
        yield* handleLine(fragments.length === 1 ? fragments[0] : Buffer.concat(fragments, pendingLength));
      }
      const trailing: SdkEvent[] = [];
      repair.finish((repaired) => trailing.push(repaired));
      for (const repaired of trailing) {
        eventsWritten++;
        if (!endsWithNewline) yield Buffer.from('\n');
        endsWithNewline = true;
        yield Buffer.from(`${JSON.stringify(repaired)}\n`);
      }
    }
    await pipeline(output(), rewrite.output, signal ? { signal } : {});
    throwIfAborted(signal);
    return { eventsRead, eventsWritten, repairs: repair.repairs, digest: hash.digest('hex') };
  } catch (err) {
    if (signal?.aborted) throw new RepairSkipped('aborted', 'Transcript scan aborted');
    throw err;
  } finally {
    signal?.removeEventListener('abort', onAbort);
    if (stream && !stream.destroyed) stream.destroy();
    if (fh) await fh.close();
  }
}

function sameFile(before: BigIntStats, after: BigIntStats): boolean {
  return before.dev === after.dev && before.ino === after.ino && before.size === after.size
    && before.mtimeNs === after.mtimeNs && before.ctimeNs === after.ctimeNs;
}

async function assertIdleSnapshot(
  dir: string,
  filePath: string,
  snapshot: BigIntStats,
  signal?: AbortSignal,
): Promise<void> {
  throwIfAborted(signal);
  // SDK lock files are advisory hints, not an exclusive OS lock.
  for (const name of await fs.readdir(dir)) {
    if (!name.startsWith('inuse.') || !name.endsWith('.lock')) continue;
    const pid = Number(name.slice('inuse.'.length, -'.lock'.length));
    if (Number.isSafeInteger(pid) && pid > 0 && isPidAlive(pid)) {
      throw new RepairSkipped('in-use', 'An active SDK process holds this session; leaving its transcript alone');
    }
  }
  throwIfAborted(signal);
  if (!sameFile(snapshot, await fs.stat(filePath, { bigint: true }))) {
    throw new RepairSkipped('source-changed', 'Transcript changed during recovery; leaving it alone');
  }
}

/**
 * Path to the canonical Copilot CLI session-state directory for a given
 * sessionId, using its configured store when provided.
 */
export function sessionDirFor(sessionId: string, configDirectory = join(homedir(), '.copilot')): string {
  return join(configDirectory, 'session-state', sessionId);
}

/**
 * Stream `events.jsonl`, then, only when needed, stream a second pass into
 * a unique candidate and byte-exact backup. Verify both passes before an
 * atomic replacement. A healthy file is never rewritten or backed up.
 *
 * Note on concurrent access: the Copilot CLI uses a per-session lock
 * file `inuse.<pid>.lock` while a CopilotSession is hot. Live holders,
 * overlapping local repairs and detected file changes abort recovery.
 * These advisory checks cannot exclude an uncooperative writer: callers
 * must still confine repair to `worker.ensureSession()` before calling
 * `resumeSession`.
 */
function normalizedPath(p: string): string {
  return process.platform === 'win32' ? resolve(p).toLowerCase() : resolve(p);
}

async function pruneTranscriptBackups(
  dir: string,
  keepPath: string | undefined,
  maxBackups: number,
  slog: Logger,
  signal?: AbortSignal,
): Promise<number> {
  if (signal?.aborted) return 0;
  const normalizedKeep = keepPath ? normalizedPath(keepPath) : undefined;
  const minKeep = normalizedKeep ? 1 : 0;
  const retain = Number.isFinite(maxBackups)
    ? Math.max(minKeep, Math.floor(maxBackups))
    : DEFAULT_MAX_TRANSCRIPT_BACKUPS;
  try {
    const entries = await fs.readdir(dir, { withFileTypes: true });
    if (signal?.aborted) return 0;
    const valid: Array<{
      name: string;
      fullPath: string;
      mtimeMs: number;
      embeddedTs: number;
      size: number;
      pinned: boolean;
    }> = [];
    const staleEmpty: Array<{ fullPath: string; size: number }> = [];
    for (const entry of entries) {
      if (entry.name === 'events.jsonl' || !entry.name.startsWith(BACKUP_PREFIX)) continue;
      if (!entry.isFile() || entry.isSymbolicLink()) continue;
      const fullPath = join(dir, entry.name);
      let st: Stats;
      try {
        st = await fs.lstat(fullPath);
      } catch (err) {
        if ((err as NodeJS.ErrnoException).code !== 'ENOENT') {
          slog.warn('repair: failed to inspect transcript backup during pruning', {
            backupPath: fullPath, err: (err as Error).message,
          });
        }
        continue;
      }
      if (!st.isFile() || st.isSymbolicLink()) continue;
      const pinned = normalizedKeep !== undefined && normalizedPath(fullPath) === normalizedKeep;
      if (st.size === 0 && !pinned) {
        staleEmpty.push({ fullPath, size: st.size });
        continue;
      }
      const match = BACKUP_TS_PATTERN.exec(entry.name);
      const embeddedTs = match ? Number(match[1]) : 0;
      valid.push({
        name: entry.name,
        fullPath,
        mtimeMs: st.mtimeMs,
        embeddedTs: Number.isFinite(embeddedTs) ? embeddedTs : 0,
        size: st.size,
        pinned,
      });
    }
    valid.sort((a, b) => {
      if (a.pinned !== b.pinned) return a.pinned ? -1 : 1;
      if (b.mtimeMs !== a.mtimeMs) return b.mtimeMs - a.mtimeMs;
      if (b.embeddedTs !== a.embeddedTs) return b.embeddedTs - a.embeddedTs;
      return b.name.localeCompare(a.name);
    });
    const toDelete = [...valid.slice(retain), ...staleEmpty];
    if (toDelete.length === 0) return 0;
    let pruned = 0;
    let freedBytes = 0;
    for (const candidate of toDelete) {
      if (signal?.aborted) break;
      try {
        await fs.rm(candidate.fullPath, { force: true });
        pruned++;
        freedBytes += candidate.size;
      } catch (err) {
        slog.warn('repair: failed to prune stale transcript backup', {
          backupPath: candidate.fullPath, err: (err as Error).message,
        });
      }
    }
    if (pruned > 0) {
      slog.info('repair: pruned stale transcript backups', {
        pruned,
        kept: Math.min(valid.length, retain),
        maxBackups: retain,
        freedBytes,
      });
    }
    return pruned;
  } catch (err) {
    slog.warn('repair: transcript backup pruning failed; continuing normally', {
      err: (err as Error).message,
    });
    return 0;
  }
}

export async function repairSessionTranscript(
  sessionId: string,
  log: Logger,
  configDirectory?: string,
  options?: TranscriptRepairOptions,
): Promise<TranscriptRepairResult> {
  const dir = sessionDirFor(sessionId, configDirectory);
  const filePath = join(dir, 'events.jsonl');
  const slog = log.child({ sessionId, file: filePath });
  const maxBackups = options?.maxBackups ?? DEFAULT_MAX_TRANSCRIPT_BACKUPS;
  const largeTranscriptWarnBytes = options?.largeTranscriptWarnBytes ?? LARGE_TRANSCRIPT_WARN_BYTES;
  const signal = options?.signal;

  const result: TranscriptRepairResult = {
    filePath, changed: false, eventsRead: 0, eventsWritten: 0, repairs: [],
  };
  if (signal?.aborted) {
    slog.warn('repair: recovery aborted before start', { reason: 'aborted' });
    return { ...result, skipped: 'aborted' };
  }
  const key = normalizedPath(filePath);
  if (activeRepairs.has(key)) {
    slog.warn('repair: another local recovery is scanning this session');
    return { ...result, skipped: 'in-use' };
  }
  activeRepairs.add(key);
  const nonce = randomUUID();
  const tmpPath = `${filePath}.repair-tmp.${nonce}`;
  const backupPath = `${filePath}.bak.${Date.now()}.${nonce}`;
  let candidate: FileHandle | undefined;
  let backup: FileHandle | undefined;
  let backupReady = false;
  try {
    let snapshot: BigIntStats;
    try {
      snapshot = await fs.stat(filePath, { bigint: true });
    } catch (err) {
      if ((err as NodeJS.ErrnoException).code === 'ENOENT') {
        verifiedPrefixCache.delete(key);
        return { ...result, skipped: 'file-missing' };
      }
      throw err;
    }
    const fileSize = Number(snapshot.size);
    result.fileSizeBytes = fileSize;
    await assertIdleSnapshot(dir, filePath, snapshot, signal);
    if (fileSize === 0) {
      verifiedPrefixCache.delete(key);
      return { ...result, skipped: 'empty-file' };
    }
    if (Number.isFinite(largeTranscriptWarnBytes) && largeTranscriptWarnBytes > 0
      && fileSize >= largeTranscriptWarnBytes) {
      slog.warn('repair: large session transcript detected; consider starting a fresh session (/new-session) to avoid slow cold resumes', {
        sizeBytes: fileSize,
        sizeMiB: Math.round((fileSize / (1024 * 1024)) * 10) / 10,
        warnThresholdMiB: Math.round((largeTranscriptWarnBytes / (1024 * 1024)) * 10) / 10,
      });
    }

    const cached = getCachedPrefix(key);
    if (cached) {
      if (await verifyCachedPrefix(filePath, snapshot, cached, signal)) {
        if (fileSize === cached.verifiedBytes) {
          await assertIdleSnapshot(dir, filePath, snapshot, signal);
          const pruned = await pruneTranscriptBackups(dir, undefined, maxBackups, slog, signal);
          return {
            ...result,
            eventsRead: cached.eventsRead,
            eventsWritten: cached.eventsRead,
            scanMode: 'cached',
            incremental: true,
            bytesScanned: 0,
            ...(pruned > 0 ? { prunedBackups: pruned } : {}),
          };
        }
        try {
          const tail = await scanTranscriptReadOnly(filePath, {
            startOffset: cached.verifiedBytes,
            computeDigest: false,
            signal,
          });
          if (tail.bytesRead !== fileSize - cached.verifiedBytes) {
            verifiedPrefixCache.delete(key);
            throw new RepairSkipped('source-changed', 'Transcript size changed during incremental scan; leaving it alone');
          }
          if (tail.repairs.length === 0 && tail.isClean) {
            await assertIdleSnapshot(dir, filePath, snapshot, signal);
            const totalEvents = cached.eventsRead + tail.eventsRead;
            if (tail.endsWithNewline) {
              const updated = await captureVerifiedPrefix(filePath, snapshot, totalEvents, signal);
              if (updated) setCachedPrefix(key, updated);
            }
            const pruned = await pruneTranscriptBackups(dir, undefined, maxBackups, slog, signal);
            return {
              ...result,
              eventsRead: totalEvents,
              eventsWritten: totalEvents,
              scanMode: 'incremental',
              incremental: true,
              bytesScanned: tail.bytesRead,
              ...(pruned > 0 ? { prunedBackups: pruned } : {}),
            };
          }
          // Appended tail needs repair; invalidate cached prefix and fall back
          // to a full two-pass scan, backup, and atomic rewrite.
          verifiedPrefixCache.delete(key);
        } catch (tailErr) {
          if ((tailErr instanceof RepairSkipped && tailErr.reason === 'aborted') || signal?.aborted) {
            throw tailErr;
          }
          verifiedPrefixCache.delete(key);
          if (tailErr instanceof RepairSkipped
            && (tailErr.reason === 'in-use' || tailErr.reason === 'source-changed')) {
            throw tailErr;
          }
          // Any parse/resource/read anomaly on an incremental tail falls back
          // to a full scan from byte 0 so reporting and recovery stay exact.
        }
      } else {
        verifiedPrefixCache.delete(key);
      }
    }

    const scanned = await scanTranscriptReadOnly(filePath, {
      startOffset: 0,
      computeDigest: true,
      signal,
    });
    result.eventsRead = scanned.eventsRead;
    result.scanMode = 'full';
    result.bytesScanned = scanned.bytesRead;
    await assertIdleSnapshot(dir, filePath, snapshot, signal);
    if (scanned.bytesRead !== fileSize) {
      throw new RepairSkipped('source-changed', 'Transcript size changed during scan; leaving it alone');
    }
    if (scanned.repairs.length === 0 && scanned.isClean) {
      if (scanned.endsWithNewline) {
        const entry = await captureVerifiedPrefix(filePath, snapshot, scanned.eventsRead, signal);
        if (entry) setCachedPrefix(key, entry);
      } else {
        verifiedPrefixCache.delete(key);
      }
      const pruned = await pruneTranscriptBackups(dir, undefined, maxBackups, slog, signal);
      return {
        ...result,
        eventsWritten: scanned.eventsRead,
        ...(pruned > 0 ? { prunedBackups: pruned } : {}),
      };
    }

    verifiedPrefixCache.delete(key);
    slog.warn('repair: orphaned tool_use blocks detected; staging recovery', {
      eventsRead: scanned.eventsRead, repairCount: scanned.repairs.length,
    });
    await assertIdleSnapshot(dir, filePath, snapshot, signal);
    backup = await fs.open(backupPath, 'wx', 0o600);
    candidate = await fs.open(tmpPath, 'wx', Number(snapshot.mode));
    const rewritten = await scanTranscriptRewrite(filePath, {
      output: candidate.createWriteStream({ autoClose: true, flush: true }),
      backup,
    }, signal);
    if (rewritten.digest !== scanned.digest) {
      throw new RepairSkipped('source-changed', 'Recovery passes saw different transcript bytes');
    }
    await backup.sync();
    await backup.close();
    await candidate.close();
    backupReady = true;
    result.backupPath = backupPath;
    await assertIdleSnapshot(dir, filePath, snapshot, signal);
    throwIfAborted(signal);
    await fs.rename(tmpPath, filePath);
    result.changed = true;
    result.eventsWritten = rewritten.eventsWritten;
    result.repairs = rewritten.repairs;
    slog.info('repair: transcript rewritten', {
      eventsBefore: result.eventsRead, eventsAfter: result.eventsWritten,
      repairs: result.repairs.length, backupPath,
    });
    const pruned = await pruneTranscriptBackups(dir, backupPath, maxBackups, slog, signal);
    if (pruned > 0) result.prunedBackups = pruned;
    return result;
  } catch (err) {
    const reason = err instanceof RepairSkipped
      ? err.reason
      : (signal?.aborted ? 'aborted' : 'io-error');
    if (reason !== 'aborted' && reason !== 'in-use') verifiedPrefixCache.delete(key);
    slog.warn('repair: recovery aborted; original transcript not replaced', {
      reason, err: (err as Error).message,
    });
    return { ...result, skipped: reason };
  } finally {
    try {
      if (candidate) await candidate.close();
      if (backup) await backup.close();
      if (candidate && !result.changed) await fs.rm(tmpPath, { force: true });
      if (backup && !backupReady) await fs.rm(backupPath, { force: true });
    } catch (err) {
      slog.error('repair: temporary-file cleanup failed', { err: (err as Error).message });
    } finally {
      activeRepairs.delete(key);
    }
  }
}
