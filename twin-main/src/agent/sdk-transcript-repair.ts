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
//   write. Repair is purely additive (inject) + a small number of late-
//   complete deletions; the backup makes any rollback trivial.
// - Skip if there's nothing to repair so a healthy session pays no IO
//   cost beyond a single read.
// - Best-effort: any IO or parse error is logged at WARN and the session
//   is left untouched.

import { promises as fs, createReadStream, type Stats } from 'node:fs';
import type { FileHandle } from 'node:fs/promises';
import { createHash, randomUUID } from 'node:crypto';
import { homedir } from 'node:os';
import { join, resolve } from 'node:path';
import { pipeline } from 'node:stream/promises';
import type { Writable } from 'node:stream';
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
  /** Set when the repair was skipped for a structural reason
   *  (e.g. file missing). */
  skipped?: 'file-missing' | 'empty-file' | 'parse-error' | 'in-use'
    | 'resource-limit' | 'source-changed' | 'io-error';
}

const MAX_LINE_BYTES = 64 * 1024 * 1024;
const MAX_REPAIR_RECORDS = 10_000;
const MAX_METADATA_CHARS = 8 * 1024 * 1024;
const activeRepairs = new Set<string>();

class RepairSkipped extends Error {
  constructor(readonly reason: NonNullable<TranscriptRepairResult['skipped']>, message: string) {
    super(message);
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
          '(dispatch_sub_agent, etc.), reconcile its actual status and effects before retrying.',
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
  for (const event of events) {
    for (const repaired of repair.accept(event)) out.push(repaired);
  }
  for (const repaired of repair.finish()) out.push(repaired);
  return { events: out, repairs: repair.repairs };
}

class TranscriptRepair {
  readonly repairs: OrphanRepairRecord[] = [];
  private readonly openTools = new Map<string, OpenToolInfo>();
  private readonly synthesizedCallIds = new Set<string>();
  private openChars = 0;
  private repairChars = 0;

  constructor(private readonly bounded = false) {}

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

  private *flush(kind: OrphanKind): Generator<SdkEvent> {
    for (const [callId, info] of this.openTools) {
      this.openTools.delete(callId);
      this.openChars -= JSON.stringify([callId, info]).length;
      this.record({ callId, toolName: info.toolName, kind, originalTs: info.ts });
      this.synthesizedCallIds.add(callId);
      yield makeSyntheticCompletion(callId, info);
    }
  }

  *accept(event: SdkEvent): Generator<SdkEvent> {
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
      yield* this.flush('missing-completion-before-next-turn');

      yield event;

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
      yield* this.flush('missing-completion-before-user-message');
      yield event;
      return;
    }

    if (event.type === 'tool.execution_complete' && event.data?.toolCallId) {
      const callId = event.data.toolCallId;
      const info = this.openTools.get(callId);
      if (info) {
        this.openTools.delete(callId);
        this.openChars -= JSON.stringify([callId, info]).length;
        yield event;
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
      yield event;
      return;
    }

    yield event;
  }

  // Anything still open at end-of-stream: tool started, worker died.
  // Append synthetics at EOF so that when the SDK resumes the session and
  // the next user.message arrives, the reconstructed prompt has a
  // tool_result for every tool_use.
  *finish(): Generator<SdkEvent> {
    yield* this.flush('open-at-eof');
  }
}

async function* transcriptLines(
  filePath: string,
  onChunk: (chunk: Buffer) => Promise<void>,
): AsyncGenerator<Buffer> {
  let fragments: Buffer[] = [];
  let length = 0;
  for await (const chunk of createReadStream(filePath)) {
    await onChunk(chunk);
    let start = 0;
    while (start < chunk.length) {
      const newline = chunk.indexOf(10, start);
      const end = newline === -1 ? chunk.length : newline + 1;
      const fragment = chunk.subarray(start, end);
      length += fragment.length;
      if (length > MAX_LINE_BYTES) {
        throw new RepairSkipped('resource-limit', 'Transcript record exceeds the 64 MiB recovery limit');
      }
      fragments.push(fragment);
      if (newline !== -1) {
        yield fragments.length === 1 ? fragments[0] : Buffer.concat(fragments, length);
        fragments = [];
        length = 0;
      }
      start = end;
    }
  }
  if (length > 0) yield Buffer.concat(fragments, length);
}

async function scanTranscript(
  filePath: string,
  rewrite?: { output: Writable; backup: FileHandle },
): Promise<{ eventsRead: number; eventsWritten: number; repairs: OrphanRepairRecord[]; digest: string }> {
  const hash = createHash('sha256');
  const repair = new TranscriptRepair(true);
  let eventsRead = 0;
  let eventsWritten = 0;
  async function* output(): AsyncGenerator<Buffer> {
    let lineNo = 0;
    let endsWithNewline = true;
    for await (const line of transcriptLines(filePath, async (chunk) => {
      hash.update(chunk);
      if (rewrite) await rewrite.backup.writeFile(chunk);
    })) {
      lineNo++;
      const text = line.toString('utf8');
      if (text === '\n') {
        endsWithNewline = true;
        yield line;
        continue;
      }
      let event: SdkEvent;
      try {
        const parsed: unknown = JSON.parse(text);
        if (!parsed || typeof parsed !== 'object' || !('type' in parsed) || typeof parsed.type !== 'string') {
          throw new Error('Invalid SDK event');
        }
        event = parsed as SdkEvent;
      } catch {
        throw new RepairSkipped('parse-error', `Malformed SDK event at line ${lineNo}`);
      }
      eventsRead++;
      for (const repaired of repair.accept(event)) {
        eventsWritten++;
        if (repaired === event) {
          endsWithNewline = line[line.length - 1] === 10;
          yield line;
        } else {
          endsWithNewline = true;
          yield Buffer.from(`${JSON.stringify(repaired)}\n`);
        }
      }
    }
    for (const repaired of repair.finish()) {
      eventsWritten++;
      if (!endsWithNewline) yield Buffer.from('\n');
      endsWithNewline = true;
      yield Buffer.from(`${JSON.stringify(repaired)}\n`);
    }
  }
  if (rewrite) await pipeline(output(), rewrite.output);
  else for await (const _ of output()) { /* Drain without retaining history. */ }
  return { eventsRead, eventsWritten, repairs: repair.repairs, digest: hash.digest('hex') };
}

function sameFile(before: Stats, after: Stats): boolean {
  return before.dev === after.dev && before.ino === after.ino && before.size === after.size
    && before.mtimeMs === after.mtimeMs && before.ctimeMs === after.ctimeMs;
}

async function assertIdleSnapshot(dir: string, filePath: string, snapshot: Stats): Promise<void> {
  // SDK lock files are advisory hints, not an exclusive OS lock.
  for (const name of await fs.readdir(dir)) {
    if (!name.startsWith('inuse.') || !name.endsWith('.lock')) continue;
    const pid = Number(name.slice('inuse.'.length, -'.lock'.length));
    if (Number.isSafeInteger(pid) && pid > 0 && isPidAlive(pid)) {
      throw new RepairSkipped('in-use', 'An active SDK process holds this session; leaving its transcript alone');
    }
  }
  if (!sameFile(snapshot, await fs.stat(filePath))) {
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
 * must still confine repair to (a) boot before workers spawn, or (b)
 * `worker.ensureSession()` before the first `resumeSession`.
 */
export async function repairSessionTranscript(
  sessionId: string,
  log: Logger,
  configDirectory?: string,
): Promise<TranscriptRepairResult> {
  const dir = sessionDirFor(sessionId, configDirectory);
  const filePath = join(dir, 'events.jsonl');
  const slog = log.child({ sessionId, file: filePath });

  const result: TranscriptRepairResult = {
    filePath, changed: false, eventsRead: 0, eventsWritten: 0, repairs: [],
  };
  const key = process.platform === 'win32' ? resolve(filePath).toLowerCase() : resolve(filePath);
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
    let snapshot: Stats;
    try {
      snapshot = await fs.stat(filePath);
    } catch (err) {
      if ((err as NodeJS.ErrnoException).code === 'ENOENT') return { ...result, skipped: 'file-missing' };
      throw err;
    }
    await assertIdleSnapshot(dir, filePath, snapshot);
    if (snapshot.size === 0) return { ...result, skipped: 'empty-file' };
    const scanned = await scanTranscript(filePath);
    result.eventsRead = scanned.eventsRead;
    await assertIdleSnapshot(dir, filePath, snapshot);
    if (scanned.repairs.length === 0) {
      return { ...result, eventsWritten: scanned.eventsRead };
    }

    slog.warn('repair: orphaned tool_use blocks detected; staging recovery', {
      eventsRead: scanned.eventsRead, repairCount: scanned.repairs.length,
    });
    await assertIdleSnapshot(dir, filePath, snapshot);
    backup = await fs.open(backupPath, 'wx', 0o600);
    candidate = await fs.open(tmpPath, 'wx', snapshot.mode);
    const rewritten = await scanTranscript(filePath, {
      output: candidate.createWriteStream({ autoClose: true, flush: true }),
      backup,
    });
    if (rewritten.digest !== scanned.digest) {
      throw new RepairSkipped('source-changed', 'Recovery passes saw different transcript bytes');
    }
    await backup.sync();
    await backup.close();
    await candidate.close();
    backupReady = true;
    result.backupPath = backupPath;
    await assertIdleSnapshot(dir, filePath, snapshot);
    await fs.rename(tmpPath, filePath);
    result.changed = true;
    result.eventsWritten = rewritten.eventsWritten;
    result.repairs = rewritten.repairs;
    slog.info('repair: transcript rewritten', {
      eventsBefore: result.eventsRead, eventsAfter: result.eventsWritten,
      repairs: result.repairs.length, backupPath,
    });
    return result;
  } catch (err) {
    const reason = err instanceof RepairSkipped ? err.reason : 'io-error';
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
