// Copyright (c) Microsoft Corporation.
// Licensed under the MIT License.

// Per-conversation SDK event log.
//
// Every SessionEvent the worker bridges from `@microsoft/copilot-sdk` is mirrored
// here to disk so the debug panel can show the FULL frame (no truncation)
// later, even after the SSE subscriber missed it (e.g. browser tab closed).
//
// Layout:
//   data/sdk-events/
//     <conversationId>/
//       2026-05-21.jsonl   <- one line per event, UTC day partitioned
//       2026-05-22.jsonl
//       _snapshot.json     <- latest distilled snapshot (persistent header
//                              cache so warm twin-main restarts don't lose
//                              the context-window number, MCP list, etc.)
//
// In addition to writing, this module keeps an in-memory `snapshot` per conv
// distilled from the latest events: model, sessionId, cwd / git, MCP servers,
// skills, custom agents, last context-window usage, tools invoked, turn
// counter. The panel's summary header is populated from that snapshot.
//
// Snapshot durability — three layers:
//   1. In-memory map, updated synchronously on every append().
//   2. _snapshot.json on disk, written debounced (300ms) after any change.
//   3. JSONL files on disk — the source of truth that everything else can
//      be rebuilt from. Used as a fallback hydration path when the
//      _snapshot.json file is missing / corrupt.
//
// Writes are queued per-conversation so we never interleave bytes from
// concurrent appendEvent() calls (very unlikely on a single-process worker,
// but cheap to be safe). Failures are logged and dropped — we never let the
// debug log crash the agent loop.

import { readdirSync, readFileSync, existsSync } from 'node:fs';
import {
  appendFile as appendFileAsync,
  mkdir as mkdirAsync,
  open as openAsync,
  readdir as readdirAsync,
  readFile as readFileAsync,
  rename as renameAsync,
  stat as statAsync,
  unlink as unlinkAsync,
  writeFile as writeFileAsync,
} from 'node:fs/promises';
import { join, resolve, sep } from 'node:path';
import { createHash } from 'node:crypto';
import { REPO_DATA_DIR } from '../config.js';
import { getLogger } from '../log.js';
import {
  redactDiagnosticText,
  stringifyDiagnostic,
} from '../diagnostic-redaction.js';

const slog = getLogger('sdk-event-log');

export interface SdkEventLogLimits {
  /** Max serialized bytes per individual JSONL frame before truncation. */
  recordBytes: number;
  /** Max bytes per YYYY-MM-DD.jsonl file before tail-trimming. */
  fileBytes: number;
  /** Max total JSONL bytes per conversation directory. */
  conversationBytes: number;
  /** Max total JSONL bytes across all conversations under data/sdk-events. */
  totalBytes: number;
  /** Max age in UTC days for non-today JSONL files. */
  retentionDays: number;
  /** Interval between periodic background prune passes (ms). */
  pruneIntervalMs: number;
}

export const SDK_EVENT_LOG_LIMITS: Readonly<SdkEventLogLimits> = Object.freeze({
  recordBytes: 256 * 1024,
  fileBytes: 8 * 1024 * 1024,
  conversationBytes: 32 * 1024 * 1024,
  totalBytes: 256 * 1024 * 1024,
  retentionDays: 14,
  pruneIntervalMs: 6 * 60 * 60 * 1000,
});

const DAY_FILE_RE = /^(\d{4}-\d{2}-\d{2})\.jsonl$/;
const TRIM_TMP_RE = /^\d{4}-\d{2}-\d{2}\.jsonl\.\d+\.\d+\.tmp$/;
const STALE_TMP_AGE_MS = 60 * 60 * 1000;

function logRoot(): string {
  return join(REPO_DATA_DIR, 'sdk-events');
}

// ── snapshot shape (what the UI summary header consumes) ─────────────────

export interface McpServerInfo {
  name: string;
  displayName?: string;
  status: string;
  source?: string;
  error?: string;
  errorClassification?: string;
}

export interface SkillInfo {
  name: string;
  description: string;
  enabled: boolean;
  source: string;
  path?: string;
  userInvocable: boolean;
}

export interface CustomAgentInfo {
  id: string;
  name: string;
  displayName: string;
  description: string;
  source: string;
  model?: string;
  tools: string[] | null;
  userInvocable: boolean;
}

export interface ToolCallInfo {
  toolCallId: string;
  toolName: string;
  mcpServerName?: string;
  startedAt: number;
  finishedAt?: number;
  success?: boolean;
  errorMessage?: string;
  turnId?: string;
}

export interface UsageSnapshot {
  /** Tokens currently in the model's context window. */
  currentTokens: number;
  /** Model context window cap. */
  tokenLimit: number;
  /** Conversation tokens (user + assistant + tool, no system). */
  conversationTokens?: number;
  /** System prompt + advisories. */
  systemTokens?: number;
  /** Tool definition tokens. */
  toolDefinitionsTokens?: number;
  /** Message count in the conversation. */
  messagesLength: number;
  /** Wall-clock ts when this usage was reported (epoch ms). */
  reportedAt: number;
}

export interface SdkSnapshot {
  conversationId: string;
  /** Total events ever written for this conv. */
  totalEvents: number;
  /** Most recent SDK session id seen via session.start / session.resume. */
  sessionId?: string;
  /** Selected model (per session.start.selectedModel or assistant.usage.model). */
  model?: string;
  /** Copilot CLI version (from session.start). */
  copilotVersion?: string;
  /** Reasoning effort, if reported. */
  reasoningEffort?: string;
  /** SDK-reported Auto/Fusion routing preference, independent of the solver model. */
  autoTier?: string;
  /** Working directory + git context. */
  cwd?: string;
  repository?: string;
  branch?: string;
  /** When the current/most-recent session was started (epoch ms). */
  sessionStartedAt?: number;
  /** Current title from session.title_changed. */
  title?: string;
  /** Most recent context window usage (from session.usage_info). */
  usage?: UsageSnapshot;
  /** Loaded skills (from session.skills_loaded). */
  skills: SkillInfo[];
  /** MCP servers + status. */
  mcpServers: McpServerInfo[];
  /** Custom sub-agents discovered by the SDK. */
  customAgents: CustomAgentInfo[];
  /** Per-turn counters. */
  turn: {
    /** Latest turnId from assistant.turn_start. */
    currentTurnId?: string;
    /** How many assistant.turn_start events we've seen. */
    turnCount: number;
    /** Whether a turn is currently in flight (turn_start seen, no idle yet). */
    inFlight: boolean;
  };
  /** Recent tool executions (cap at 50). */
  recentTools: ToolCallInfo[];
  /** Cumulative token + cost across turns (sum of assistant.usage). */
  cumulative: {
    inputTokens: number;
    outputTokens: number;
    cacheReadTokens: number;
    cacheWriteTokens: number;
    reasoningTokens: number;
    costUsd: number;
    apiCalls: number;
  };
  /** Latest error surface (model.call_failure / session.error). */
  lastError?: { message: string; at: number; kind: string; statusCode?: number; model?: string };
  /** Latest compaction snapshot (when context auto-truncated). `startedAt` is
   *  absent when only the completion event was observed — we never fabricate a
   *  start time. `success === false` must stay visible; a failed compaction
   *  may not render as a successful one. */
  lastCompaction?: {
    startedAt?: number;
    completedAt?: number;
    tokensBefore?: number;
    tokensAfter?: number;
    trigger?: string;
    success?: boolean;
    error?: string;
  };
  /** Time of last appendEvent call (epoch ms). */
  lastEventAt?: number;
  /** Provenance: where did this snapshot get populated from? Useful for
   *  debugging "context is empty" — tells us whether we replayed disk,
   *  read the persisted snapshot, or only saw live events. */
  hydration?: {
    /** 'fresh' (never persisted), 'snapshot' (loaded from _snapshot.json),
     *  'jsonl' (replayed JSONL lines), 'live' (in-memory only since boot). */
    source: 'fresh' | 'snapshot' | 'jsonl' | 'live';
    /** ms since epoch when we loaded from disk (or first saw a live event). */
    at: number;
    /** Count of events replayed at hydration time (jsonl path only). */
    replayedEvents?: number;
    /** Backfill from session.getMessages — number of events applied. */
    backfilledFromSdk?: number;
    /** Last time we wrote _snapshot.json to disk. */
    lastPersistedAt?: number;
  };
}

export function emptySnapshot(conversationId: string): SdkSnapshot {
  return {
    conversationId,
    totalEvents: 0,
    skills: [],
    mcpServers: [],
    customAgents: [],
    turn: { turnCount: 0, inFlight: false },
    recentTools: [],
    cumulative: {
      inputTokens: 0, outputTokens: 0,
      cacheReadTokens: 0, cacheWriteTokens: 0,
      reasoningTokens: 0, costUsd: 0, apiCalls: 0,
    },
    hydration: { source: 'fresh', at: Date.now() },
  };
}

// ── file IO helpers ──────────────────────────────────────────────────────

function utcDayKey(d: Date = new Date()): string {
  const yyyy = d.getUTCFullYear();
  const mm = String(d.getUTCMonth() + 1).padStart(2, '0');
  const dd = String(d.getUTCDate()).padStart(2, '0');
  return `${yyyy}-${mm}-${dd}`;
}

function convDir(conversationId: string): string {
  // Sanitize for filesystem use. Keep alphanumerics, hyphens, underscores,
  // and dots; replace everything else (including colons — which Teams ids
  // contain but Windows disallows in paths — and path separators) with '_'.
  // Strip any leading dots so we never write to /.<x>.
  const safe = conversationId.replace(/[^A-Za-z0-9._-]/g, '_').replace(/^\.+/, '_');
  const root = resolve(logRoot());
  const directory = resolve(root, safe);
  if (!directory.startsWith(root + sep)) throw new Error('INVALID_SDK_LOG_PATH');
  return directory;
}

function dayFile(conversationId: string, day: string): string {
  if (!/^\d{4}-\d{2}-\d{2}$/.test(day)) throw new Error('INVALID_SDK_LOG_DAY');
  const root = resolve(convDir(conversationId));
  const file = resolve(root, `${day}.jsonl`);
  if (!file.startsWith(root + sep)) throw new Error('INVALID_SDK_LOG_PATH');
  return file;
}

function snapshotFile(conversationId: string): string {
  const root = resolve(convDir(conversationId));
  const file = resolve(root, '_snapshot.json');
  if (!file.startsWith(root + sep)) throw new Error('INVALID_SDK_LOG_PATH');
  return file;
}

function safeSlicePreview(text: string, maxChars: number): string {
  if (maxChars <= 0) return '';
  if (text.length <= maxChars) return text;
  let end = maxChars;
  const code = text.charCodeAt(end - 1);
  if (code >= 0xd800 && code <= 0xdbff) end--;
  return text.slice(0, end);
}

/**
 * Tail-trim a JSONL file to at most `keepBytes` bytes of complete newest
 * records using a bounded tail read (safe on multi-GB pre-existing files).
 * Replaces the file atomically via a sibling temp file + rename.
 */
async function tailTrimFileAsync(filePath: string, keepBytes: number): Promise<number> {
  const fh = await openAsync(filePath, 'r');
  let tail: Buffer;
  try {
    const st = await fh.stat();
    if (st.size <= keepBytes) return st.size;
    const readLen = Math.max(0, Math.min(st.size, keepBytes));
    if (readLen === 0) {
      tail = Buffer.alloc(0);
    } else {
      const start = st.size - readLen;
      const buf = Buffer.allocUnsafe(readLen);
      const { bytesRead } = await fh.read(buf, 0, readLen, start);
      tail = buf.subarray(0, bytesRead);
      if (start > 0) {
        const firstNl = tail.indexOf(10);
        tail = firstNl >= 0 ? tail.subarray(firstNl + 1) : Buffer.alloc(0);
      }
      const lastNl = tail.lastIndexOf(10);
      tail = lastNl >= 0 ? tail.subarray(0, lastNl + 1) : Buffer.alloc(0);
    }
  } finally {
    await fh.close();
  }
  const tmpPath = `${filePath}.${process.pid}.${Date.now()}.tmp`;
  try {
    await writeFileAsync(tmpPath, tail);
    await renameAsync(tmpPath, filePath);
    return tail.length;
  } catch (err) {
    try { await unlinkAsync(tmpPath); } catch { /* ignore */ }
    throw err;
  }
}

interface SdkEventCursor {
  scope: string;
  day: string;
  offset: number;
  anchor: string;
}

export interface SdkEventPage {
  days: { day: string; size: number }[];
  items: unknown[];
  cursor: string | null;
  resetRequired: boolean;
}

export interface SdkEventPruneSummary {
  removedFiles: number;
  trimmedFiles: number;
  reclaimedBytes: number;
  remainingBytes: number;
}

function cursorAnchor(bytes: Buffer, offset: number): string {
  return createHash('sha256').update(bytes.subarray(Math.max(0, offset - 128), offset)).digest('hex');
}

// ── writer ────────────────────────────────────────────────────────────────

export class SdkEventLog {
  private readonly limits: Readonly<SdkEventLogLimits>;
  private snapshots = new Map<string, SdkSnapshot>();
  /** Per-conversation FIFO of pending writes, serialized so we never
   *  interleave bytes on the same file descriptor. */
  private queues = new Map<string, Promise<void>>();
  /** Directories already known to exist (eliminates synchronous mkdirSync on hot paths). */
  private knownDirs = new Set<string>();
  /** Cached byte size per JSONL day file (avoids stat on every append). */
  private fileSizes = new Map<string, number>();
  /** Count of active queued/executing writes per resolved conversation directory. */
  private inFlightWrites = new Map<string, number>();
  /** Last UTC day written per conversation (triggers per-conv retention on rollover). */
  private lastDayByConv = new Map<string, string>();
  /** Accumulated bytes appended since the last full prune pass. */
  private bytesSinceLastPrune = 0;
  /** Periodic background retention timer (started by server runtime). */
  private pruneTimer: NodeJS.Timeout | null = null;
  /** In-flight full prune promise (prevents overlapping prune sweeps). */
  private pruneInFlight: Promise<SdkEventPruneSummary> | null = null;
  /** Per-conversation pending snapshot-persist timer handle. We coalesce
   *  multiple appends within ~300ms into a single _snapshot.json write. */
  private persistTimers = new Map<string, NodeJS.Timeout>();
  /** Snapshot persistence debounce window (ms). Picked to keep us well
   *  under the typical inter-event delay during a turn while still
   *  batching the burst of synchronous events at session.start. */
  private static readonly PERSIST_DEBOUNCE_MS = 300;

  constructor(limits?: Partial<SdkEventLogLimits>) {
    this.limits = Object.freeze({ ...SDK_EVENT_LOG_LIMITS, ...limits });
  }

  /**
   * Start startup + periodic retention pruning. Safe to call once at server boot.
   * Never throws; cleanup errors degrade to warnings.
   */
  startRetention(): void {
    void this.pruneNow();
    if (this.pruneTimer || this.limits.pruneIntervalMs <= 0) return;
    this.pruneTimer = setInterval(() => {
      void this.pruneNow();
    }, this.limits.pruneIntervalMs);
    this.pruneTimer.unref?.();
  }

  /** Stop periodic retention pruning. */
  stopRetention(): void {
    if (this.pruneTimer) {
      clearInterval(this.pruneTimer);
      this.pruneTimer = null;
    }
  }

  /** Flush pending snapshots/writes and stop retention timers on clean shutdown. */
  async close(): Promise<void> {
    this.stopRetention();
    const persistRuns: Promise<void>[] = [];
    for (const [conversationId, timer] of this.persistTimers.entries()) {
      clearTimeout(timer);
      this.persistTimers.delete(conversationId);
      persistRuns.push(this.persistSnapshot(conversationId));
    }
    await Promise.allSettled([
      ...persistRuns,
      ...this.queues.values(),
      ...(this.pruneInFlight ? [this.pruneInFlight] : []),
    ]);
  }

  private async ensureDirAsync(dir: string): Promise<void> {
    if (this.knownDirs.has(dir)) return;
    await mkdirAsync(dir, { recursive: true });
    this.knownDirs.add(dir);
  }

  private formatBoundedLine(wallTime: string, redactedEvent: unknown): { line: string; bytes: number } {
    const rawLine = JSON.stringify({ wallTime, event: redactedEvent }) + '\n';
    const rawBytes = Buffer.byteLength(rawLine, 'utf8');
    if (rawBytes <= this.limits.recordBytes) {
      return { line: rawLine, bytes: rawBytes };
    }
    const evObj = redactedEvent && typeof redactedEvent === 'object'
      ? (redactedEvent as { type?: unknown; id?: unknown })
      : undefined;
    const baseEvent: Record<string, unknown> = {
      type: typeof evObj?.type === 'string' ? evObj.type : 'unknown',
      ...(typeof evObj?.id === 'string' ? { id: evObj.id } : {}),
      truncated: true,
      originalBytes: rawBytes,
    };
    const overhead = Buffer.byteLength(JSON.stringify({ wallTime, event: { ...baseEvent, preview: '' } }) + '\n', 'utf8');
    const availableBytes = Math.max(0, this.limits.recordBytes - overhead);
    // Conservative char budget for multi-byte UTF-8, then trim down if still over byte limit.
    let previewChars = Math.min(8192, Math.floor(availableBytes / 4));
    let preview = safeSlicePreview(rawLine, previewChars);
    let truncatedLine = JSON.stringify({ wallTime, event: { ...baseEvent, preview } }) + '\n';
    let bytes = Buffer.byteLength(truncatedLine, 'utf8');
    while (bytes > this.limits.recordBytes && previewChars > 0) {
      previewChars = Math.floor(previewChars / 2);
      preview = safeSlicePreview(rawLine, previewChars);
      truncatedLine = JSON.stringify({ wallTime, event: { ...baseEvent, preview } }) + '\n';
      bytes = Buffer.byteLength(truncatedLine, 'utf8');
    }
    if (bytes > this.limits.recordBytes) {
      truncatedLine = JSON.stringify({ wallTime, event: baseEvent }) + '\n';
      bytes = Buffer.byteLength(truncatedLine, 'utf8');
    }
    return { line: truncatedLine, bytes };
  }

  /**
   * Append a raw SDK SessionEvent + update the in-memory snapshot.
   *
   * Never throws — IO failures are logged and dropped so the agent loop is
   * insulated from debug-only failures.
   */
  append(conversationId: string, event: unknown): void {
    // High-volume streaming shell chunks (tool.shell_output) still reach live
    // SSE subscribers via SseBroker before this call, do not affect SdkSnapshot,
    // and previously caused multi-GB daily disk growth + main-thread redaction
    // storms. Tool lifecycle/results remain persisted via tool.execution_*.
    const rawType = event && typeof event === 'object' ? (event as { type?: unknown }).type : undefined;
    if (rawType === 'tool.shell_output') return;

    event = JSON.parse(stringifyDiagnostic({ event })).event;
    // Update the in-memory snapshot synchronously so callers reading the
    // snapshot right after returning see the new state.
    const snap = this.getOrCreate(conversationId);
    snap.totalEvents += 1;
    snap.lastEventAt = Date.now();
    try { applyEventToSnapshot(snap, event); }
    catch (err) { slog.warn('snapshot apply threw', { err: (err as Error).message }); }

    // Serialize bytes to disk through a per-conv promise chain (zero sync fs on hot path).
    const wallTime = new Date().toISOString();
    const { line, bytes: lineBytes } = this.formatBoundedLine(wallTime, event);
    const day = utcDayKey();
    const dir = convDir(conversationId);
    const path = dayFile(conversationId, day);
    const dayChanged = this.lastDayByConv.get(conversationId) !== day;
    this.lastDayByConv.set(conversationId, day);

    this.inFlightWrites.set(dir, (this.inFlightWrites.get(dir) ?? 0) + 1);
    const prev = this.queues.get(conversationId) ?? Promise.resolve();
    const next = prev
      .catch(() => { /* prior error already logged */ })
      .then(async () => {
        await this.ensureDirAsync(dir);
        let knownSize = this.fileSizes.get(path);
        if (knownSize === undefined) {
          try { knownSize = (await statAsync(path)).size; }
          catch (err) {
            if ((err as NodeJS.ErrnoException).code === 'ENOENT') knownSize = 0;
            else throw err;
          }
        }
        if (knownSize > 0 && knownSize + lineBytes > this.limits.fileBytes) {
          const keepBytes = Math.max(0, Math.min(Math.floor(this.limits.fileBytes / 2), this.limits.fileBytes - lineBytes));
          try {
            knownSize = await tailTrimFileAsync(path, keepBytes);
          } catch (err) {
            slog.warn('sdk-event-log tail trim failed', {
              conversationId,
              path,
              err: (err as Error).message,
            });
          }
        }
        try {
          await appendFileAsync(path, line, 'utf8');
        } catch (err) {
          if ((err as NodeJS.ErrnoException)?.code === 'ENOENT') {
            this.knownDirs.delete(dir);
            await this.ensureDirAsync(dir);
            knownSize = 0;
            await appendFileAsync(path, line, 'utf8');
          } else {
            throw err;
          }
        }
        knownSize += lineBytes;
        this.fileSizes.set(path, knownSize);
        this.bytesSinceLastPrune += lineBytes;
        const pruneThreshold = Math.max(this.limits.fileBytes, Math.floor(this.limits.totalBytes / 8));
        if (this.bytesSinceLastPrune >= pruneThreshold) {
          this.bytesSinceLastPrune = 0;
          void this.pruneNow();
        } else if (dayChanged) {
          void this.pruneConversationDir(dir, day);
        }
      })
      .catch((err) => {
        slog.error('append failed', {
          conversationId,
          err: (err as Error).message,
          path,
        });
      })
      .finally(() => {
        const remaining = (this.inFlightWrites.get(dir) ?? 1) - 1;
        if (remaining <= 0) this.inFlightWrites.delete(dir);
        else this.inFlightWrites.set(dir, remaining);
      });
    this.queues.set(conversationId, next);

    // Schedule a debounced snapshot persist. This is fire-and-forget — the
    // JSONL line is the source of truth; _snapshot.json is just a warm
    // start cache so we don't have to replay every line at boot.
    this.scheduleSnapshotPersist(conversationId);
  }

  /**
   * Enforce per-conversation retention on one directory without scanning
   * every other conversation. Strictly protects `_snapshot.json` and `todayKey`.
   */
  private async pruneConversationDir(dir: string, todayKey: string): Promise<void> {
    try {
      const entries = await readdirAsync(dir, { withFileTypes: true });
      const cutoffDay = utcDayKey(new Date(Date.now() - this.limits.retentionDays * 86_400_000));
      const files: Array<{ path: string; day: string; size: number; mtimeMs: number; isToday: boolean }> = [];
      let totalBytes = 0;
      for (const entry of entries) {
        if (!entry.isFile()) continue;
        const match = DAY_FILE_RE.exec(entry.name);
        if (!match) continue;
        const filePath = join(dir, entry.name);
        const day = match[1];
        const isToday = day === todayKey;
        try {
          const st = await statAsync(filePath);
          if (!isToday && day < cutoffDay) {
            await unlinkAsync(filePath);
            this.fileSizes.delete(filePath);
            continue;
          }
          files.push({ path: filePath, day, size: st.size, mtimeMs: st.mtimeMs, isToday });
          totalBytes += st.size;
        } catch { /* vanished or locked — skip */ }
      }
      if (totalBytes <= this.limits.conversationBytes) return;
      files.sort((a, b) => a.day.localeCompare(b.day) || (a.mtimeMs - b.mtimeMs));
      for (const file of files) {
        if (totalBytes <= this.limits.conversationBytes) break;
        if (file.isToday) continue;
        try {
          await unlinkAsync(file.path);
          this.fileSizes.delete(file.path);
          totalBytes -= file.size;
        } catch (err) {
          slog.warn('sdk-event-log conversation prune failed', {
            path: file.path,
            err: (err as Error).message,
          });
        }
      }
    } catch (err) {
      if ((err as NodeJS.ErrnoException)?.code !== 'ENOENT') {
        slog.warn('sdk-event-log conversation prune scan failed', {
          dir,
          err: (err as Error).message,
        });
      }
    }
  }

  /**
   * Enforce all retention/size budgets across `data/sdk-events/`:
   *   1. Age expiration (`retentionDays`) for non-today JSONL files.
   *   2. Per-file cap (`fileBytes`) via bounded tail-trim.
   *   3. Per-conversation byte budget (`conversationBytes`).
   *   4. Total directory byte budget (`totalBytes`).
   *
   * Strictly matches `YYYY-MM-DD.jsonl` only — `_snapshot.json` and unrelated
   * files are never modified or deleted. Active in-flight writes are skipped.
   * All I/O errors degrade to warnings and never throw.
   */
  pruneNow(): Promise<SdkEventPruneSummary> {
    if (this.pruneInFlight) return this.pruneInFlight;
    const run = this.runPrunePass().finally(() => {
      if (this.pruneInFlight === run) this.pruneInFlight = null;
    });
    this.pruneInFlight = run;
    return run;
  }

  private async runPrunePass(): Promise<SdkEventPruneSummary> {
    const summary: SdkEventPruneSummary = {
      removedFiles: 0,
      trimmedFiles: 0,
      reclaimedBytes: 0,
      remainingBytes: 0,
    };
    const root = resolve(logRoot());
    let convDirs;
    try {
      convDirs = await readdirAsync(root, { withFileTypes: true });
    } catch (err) {
      if ((err as NodeJS.ErrnoException)?.code !== 'ENOENT') {
        slog.warn('sdk-event-log prune root read failed', { root, err: (err as Error).message });
      }
      return summary;
    }

    const nowMs = Date.now();
    const todayKey = utcDayKey(new Date(nowMs));
    const cutoffDay = utcDayKey(new Date(nowMs - this.limits.retentionDays * 86_400_000));

    interface PruneCandidate {
      dirPath: string;
      filePath: string;
      day: string;
      size: number;
      mtimeMs: number;
      isToday: boolean;
      removed: boolean;
    }

    const candidates: PruneCandidate[] = [];
    const isDirWriting = (dirPath: string): boolean => (this.inFlightWrites.get(dirPath) ?? 0) > 0;

    for (const dirent of convDirs) {
      if (!dirent.isDirectory()) continue;
      const dirPath = resolve(root, dirent.name);
      if (!dirPath.startsWith(root + sep)) continue;
      let entries;
      try {
        entries = await readdirAsync(dirPath, { withFileTypes: true });
      } catch (err) {
        slog.warn('sdk-event-log prune dir read failed', { dirPath, err: (err as Error).message });
        continue;
      }
      for (const entry of entries) {
        if (!entry.isFile()) continue;
        const filePath = join(dirPath, entry.name);
        // Reclaim abandoned tail-trim temp files from an earlier hard crash.
        if (TRIM_TMP_RE.test(entry.name)) {
          try {
            const st = await statAsync(filePath);
            if (nowMs - st.mtimeMs >= STALE_TMP_AGE_MS && !isDirWriting(dirPath)) {
              await unlinkAsync(filePath);
              summary.removedFiles++;
              summary.reclaimedBytes += st.size;
            }
          } catch { /* ignore */ }
          continue;
        }
        const match = DAY_FILE_RE.exec(entry.name);
        if (!match) continue; // Protects _snapshot.json and any non-JSONL files.
        const day = match[1];
        const isToday = day === todayKey;
        let st;
        try {
          st = await statAsync(filePath);
        } catch {
          continue;
        }
        // Pass 1: age expiration (never delete today's file or active writing dir).
        if (!isToday && day < cutoffDay && !isDirWriting(dirPath)) {
          try {
            await unlinkAsync(filePath);
            this.fileSizes.delete(filePath);
            summary.removedFiles++;
            summary.reclaimedBytes += st.size;
            continue;
          } catch (err) {
            slog.warn('sdk-event-log age prune failed', { filePath, err: (err as Error).message });
          }
        }
        candidates.push({
          dirPath,
          filePath,
          day,
          size: st.size,
          mtimeMs: st.mtimeMs,
          isToday,
          removed: false,
        });
      }
    }

    // Pass 2: enforce per-file byte limit via bounded tail-trim (reclaims huge pre-existing files).
    for (const item of candidates) {
      if (item.removed || item.size <= this.limits.fileBytes) continue;
      if (isDirWriting(item.dirPath)) continue;
      try {
        const prevSize = item.size;
        const newSize = await tailTrimFileAsync(item.filePath, Math.floor(this.limits.fileBytes / 2));
        item.size = newSize;
        this.fileSizes.set(item.filePath, newSize);
        if (newSize < prevSize) {
          summary.trimmedFiles++;
          summary.reclaimedBytes += (prevSize - newSize);
        }
      } catch (err) {
        slog.warn('sdk-event-log file trim failed', { filePath: item.filePath, err: (err as Error).message });
      }
    }

    // Pass 3: enforce per-conversation byte budget (oldest non-today files first).
    const byConv = new Map<string, PruneCandidate[]>();
    for (const item of candidates) {
      if (item.removed) continue;
      let list = byConv.get(item.dirPath);
      if (!list) { list = []; byConv.set(item.dirPath, list); }
      list.push(item);
    }
    for (const [dirPath, list] of byConv.entries()) {
      let convBytes = list.reduce((sum, item) => sum + item.size, 0);
      if (convBytes <= this.limits.conversationBytes) continue;
      list.sort((a, b) => a.day.localeCompare(b.day) || (a.mtimeMs - b.mtimeMs));
      for (const item of list) {
        if (convBytes <= this.limits.conversationBytes) break;
        if (item.isToday || isDirWriting(dirPath)) continue;
        try {
          await unlinkAsync(item.filePath);
          this.fileSizes.delete(item.filePath);
          item.removed = true;
          convBytes -= item.size;
          summary.removedFiles++;
          summary.reclaimedBytes += item.size;
        } catch (err) {
          slog.warn('sdk-event-log per-conv prune failed', { filePath: item.filePath, err: (err as Error).message });
        }
      }
    }

    // Pass 4: enforce aggregate total directory byte budget.
    const live = candidates.filter((c) => !c.removed);
    let totalBytes = live.reduce((sum, item) => sum + item.size, 0);
    if (totalBytes > this.limits.totalBytes) {
      // Prioritize removing older non-today files before touching any idle today files.
      live.sort((a, b) =>
        (Number(a.isToday) - Number(b.isToday))
        || (a.mtimeMs - b.mtimeMs)
        || a.day.localeCompare(b.day));
      for (const item of live) {
        if (totalBytes <= this.limits.totalBytes) break;
        if (isDirWriting(item.dirPath)) continue;
        try {
          await unlinkAsync(item.filePath);
          this.fileSizes.delete(item.filePath);
          item.removed = true;
          totalBytes -= item.size;
          summary.removedFiles++;
          summary.reclaimedBytes += item.size;
        } catch (err) {
          slog.warn('sdk-event-log total-budget prune failed', { filePath: item.filePath, err: (err as Error).message });
        }
      }
    }

    summary.remainingBytes = totalBytes;
    this.bytesSinceLastPrune = 0;
    if (summary.removedFiles > 0 || summary.trimmedFiles > 0) {
      slog.info('sdk-event-log pruned', { ...summary });
    }
    return summary;
  }

  /**
   * Apply a batch of events to the snapshot WITHOUT writing them to JSONL
   * or notifying SSE subscribers. Use this for `session.getMessages()`
   * backfill: events the SDK has in its history that the live stream
   * missed (because we attached `on()` after createSession returned).
   */
  applyBackfill(conversationId: string, events: unknown[]): { applied: number } {
    if (!events || events.length === 0) return { applied: 0 };
    const snap = this.getOrCreate(conversationId);
    let applied = 0;
    for (const ev of events) {
      try { applyEventToSnapshot(snap, JSON.parse(stringifyDiagnostic({ event: ev })).event); applied += 1; }
      catch (err) { slog.warn('backfill apply threw', { err: (err as Error).message }); }
    }
    if (applied > 0) {
      snap.hydration = {
        source: snap.hydration?.source ?? 'live',
        at: snap.hydration?.at ?? Date.now(),
        replayedEvents: snap.hydration?.replayedEvents,
        backfilledFromSdk: (snap.hydration?.backfilledFromSdk ?? 0) + applied,
        lastPersistedAt: snap.hydration?.lastPersistedAt,
      };
      this.scheduleSnapshotPersist(conversationId);
    }
    return { applied };
  }

  private getOrCreate(conversationId: string): SdkSnapshot {
    const existing = this.snapshots.get(conversationId);
    if (existing) return existing;
    // First touch — try to hydrate from disk synchronously so the very
    // next read (snapshot endpoint, SSE reducer) sees the persisted state.
    const hydrated = this.hydrateFromDiskSync(conversationId);
    this.snapshots.set(conversationId, hydrated);
    return hydrated;
  }

  /**
   * Build the in-memory snapshot for a conv by trying, in order:
   *   1. read _snapshot.json (warm-start cache)
   *   2. replay JSONL files (source of truth, slower)
   *   3. return an empty snapshot
   *
   * Always synchronous — the cost is bounded by the size of one
   * conversation's JSONL files (typically MBs even for very long convs)
   * and only paid once per conv per process lifetime.
   */
  private hydrateFromDiskSync(conversationId: string): SdkSnapshot {
    const snapPath = snapshotFile(conversationId);
    if (existsSync(snapPath)) {
      try {
        const raw = readFileSync(snapPath, 'utf8');
        const parsed = JSON.parse(stringifyDiagnostic(JSON.parse(raw))) as Partial<SdkSnapshot>;
        // Reattach the conversationId (defensive — the file should already
        // carry it, but we never trust on-disk JSON for routing).
        const restored: SdkSnapshot = {
          ...emptySnapshot(conversationId),
          ...parsed,
          conversationId,
          // Always reset transient turn-in-flight on restart — we'd never
          // observe the `idle` event for an old session, so leaving
          // `inFlight: true` would lie to the UI.
          turn: {
            currentTurnId: parsed.turn?.currentTurnId,
            turnCount: parsed.turn?.turnCount ?? 0,
            inFlight: false,
          },
          hydration: {
            source: 'snapshot',
            at: Date.now(),
            replayedEvents: parsed.hydration?.replayedEvents,
            backfilledFromSdk: parsed.hydration?.backfilledFromSdk,
            lastPersistedAt: parsed.hydration?.lastPersistedAt,
          },
        };
        slog.info('hydrated snapshot from disk', {
          conversationId,
          totalEvents: restored.totalEvents,
          hasUsage: !!restored.usage,
        });
        return restored;
      } catch (err) {
        slog.warn('snapshot.json read failed; falling back to JSONL replay', {
          conversationId,
          err: (err as Error).message,
        });
      }
    }
    return this.replayFromJsonlSync(conversationId);
  }

  /**
   * Walk every JSONL file under this conv's dir, oldest day first, apply
   * each event to a fresh snapshot. Synchronous on purpose so first
   * read returns a complete snapshot.
   */
  private replayFromJsonlSync(conversationId: string): SdkSnapshot {
    const dir = convDir(conversationId);
    if (!existsSync(dir)) {
      return emptySnapshot(conversationId);
    }
    let dayFiles: string[];
    try {
      const all = readdirSync(dir);
      dayFiles = all.filter((f) => f.endsWith('.jsonl')).sort();
    } catch {
      return emptySnapshot(conversationId);
    }
    if (dayFiles.length === 0) return emptySnapshot(conversationId);
    const snap = emptySnapshot(conversationId);
    let replayed = 0;
    for (const f of dayFiles) {
      let raw: string;
      try { raw = readFileSync(join(dir, f), 'utf8'); }
      catch { continue; }
      const lines = raw.split('\n');
      for (const line of lines) {
        if (!line) continue;
        let parsed: { wallTime?: string; event?: unknown };
        try { parsed = JSON.parse(line) as { wallTime?: string; event?: unknown }; }
        catch { continue; }
        if (!parsed.event) continue;
        try { applyEventToSnapshot(snap, JSON.parse(stringifyDiagnostic({ event: parsed.event })).event); }
        catch { /* skip a bad line — never crash on replay */ }
        snap.totalEvents += 1;
        if (parsed.wallTime) {
          const t = Date.parse(parsed.wallTime);
          if (Number.isFinite(t)) snap.lastEventAt = t;
        }
        replayed += 1;
      }
    }
    // Reset transient turn state — we never observed the idle event for
    // any of these turns from this process's perspective.
    snap.turn.inFlight = false;
    snap.hydration = {
      source: 'jsonl',
      at: Date.now(),
      replayedEvents: replayed,
    };
    slog.info('hydrated snapshot by replaying JSONL', {
      conversationId,
      days: dayFiles.length,
      events: replayed,
      hasUsage: !!snap.usage,
    });
    // Persist immediately so subsequent restarts hit the fast path.
    this.scheduleSnapshotPersist(conversationId);
    return snap;
  }

  /** Schedule a debounced write of _snapshot.json. Fire-and-forget. */
  private scheduleSnapshotPersist(conversationId: string): void {
    const existing = this.persistTimers.get(conversationId);
    if (existing) clearTimeout(existing);
    const t = setTimeout(() => {
      this.persistTimers.delete(conversationId);
      void this.persistSnapshot(conversationId);
    }, SdkEventLog.PERSIST_DEBOUNCE_MS);
    // Don't keep the process alive just for a debug-panel persist.
    if (typeof t.unref === 'function') t.unref();
    this.persistTimers.set(conversationId, t);
  }

  private async persistSnapshot(conversationId: string): Promise<void> {
    const snap = this.snapshots.get(conversationId);
    if (!snap) return;
    snap.hydration = {
      source: snap.hydration?.source ?? 'live',
      at: snap.hydration?.at ?? Date.now(),
      replayedEvents: snap.hydration?.replayedEvents,
      backfilledFromSdk: snap.hydration?.backfilledFromSdk,
      lastPersistedAt: Date.now(),
    };
    const path = snapshotFile(conversationId);
    const dir = convDir(conversationId);
    try {
      await this.ensureDirAsync(dir);
      await writeFileAsync(path, stringifyDiagnostic(snap, 2), 'utf8');
    } catch (err) {
      if ((err as NodeJS.ErrnoException)?.code === 'ENOENT') {
        this.knownDirs.delete(dir);
      }
      slog.warn('snapshot persist failed', {
        conversationId,
        err: (err as Error).message,
        path,
      });
    }
  }

  /** Get a defensive copy of the current snapshot for a conv. */
  getSnapshot(conversationId: string): SdkSnapshot {
    const live = this.getOrCreate(conversationId);
    // Defensive shallow-deep copy so the caller can't mutate our state.
    return {
      ...live,
      skills: [...live.skills],
      mcpServers: [...live.mcpServers],
      customAgents: [...live.customAgents],
      turn: { ...live.turn },
      recentTools: [...live.recentTools],
      cumulative: { ...live.cumulative },
      usage: live.usage ? { ...live.usage } : undefined,
      lastError: live.lastError ? { ...live.lastError } : undefined,
      lastCompaction: live.lastCompaction ? { ...live.lastCompaction } : undefined,
      hydration: live.hydration ? { ...live.hydration } : undefined,
    };
  }

  /** Best-effort in-memory reset for the debug panel. This never hydrates or
   * writes synchronously, and it is not part of session-reset correctness. */
  resetSessionSnapshot(conversationId: string): void {
    const live = this.snapshots.get(conversationId);
    if (!live) return;
    const cumulative = { ...live.cumulative };
    const totalEvents = live.totalEvents;
    const lastEventAt = live.lastEventAt;
    const hydration = live.hydration ? { ...live.hydration } : undefined;
    Object.assign(live, emptySnapshot(conversationId), {
      cumulative,
      totalEvents,
      lastEventAt,
      hydration,
    });
    this.scheduleSnapshotPersist(conversationId);
  }

  /** List which UTC days have any event for a conversation. */
  async listDays(conversationId: string): Promise<{ day: string; size: number }[]> {
    const dir = convDir(conversationId);
    try {
      const files = await readdirAsync(dir);
      const days: { day: string; size: number }[] = [];
      for (const f of files) {
        const match = DAY_FILE_RE.exec(f);
        if (!match) continue;
        try {
          const st = await statAsync(join(dir, f));
          days.push({ day: match[1], size: st.size });
        } catch { /* ignore */ }
      }
      days.sort((a, b) => (a.day < b.day ? 1 : -1));
      return days;
    } catch {
      return [];
    }
  }

  /**
   * Read the most recent N events (or a range from a specific day file).
   * Returns parsed JSON lines, newest-first by default.
   */
  async readEvents(conversationId: string, opts: { day?: string; limit?: number; offset?: number } = {}): Promise<unknown[]> {
    return (await this.readEventPage(conversationId, opts)).items;
  }

  /** Byte cursors only advance past complete JSONL lines and are scoped to one conversation. */
  async readEventPage(
    conversationId: string,
    opts: { day?: string; limit?: number; offset?: number; after?: string } = {},
  ): Promise<SdkEventPage> {
    const limit = opts.limit ?? 200;
    const offset = opts.offset ?? 0;
    const scope = createHash('sha256').update(conversationId).digest('hex').slice(0, 24);
    let after: SdkEventCursor | undefined;
    if (opts.after !== undefined) {
      try {
        if (opts.after.length > 512) throw new Error('cursor too long');
        const parsed: unknown = JSON.parse(Buffer.from(opts.after, 'base64url').toString('utf8'));
        if (!parsed || typeof parsed !== 'object') throw new Error('invalid shape');
        const value = parsed as Partial<SdkEventCursor>;
        if (value.scope !== scope || typeof value.day !== 'string' || !/^\d{4}-\d{2}-\d{2}$/.test(value.day)
          || !Number.isSafeInteger(value.offset) || Number(value.offset) < 0
          || typeof value.anchor !== 'string' || !/^[a-f0-9]{64}$/.test(value.anchor)
          || (opts.day && opts.day !== value.day)) throw new Error('invalid cursor');
        after = { scope, day: value.day, offset: Number(value.offset), anchor: value.anchor };
      } catch {
        throw new Error('INVALID_SDK_CURSOR');
      }
    }
    await this.queues.get(conversationId);
    const days = await this.listDays(conversationId);
    const selectedDays = days.map(d => d.day).filter(day => !opts.day || day === opts.day);
    const buffers = new Map<string, Buffer>();
    const read = async (day: string): Promise<Buffer> => {
      const existing = buffers.get(day);
      if (existing) return existing;
      const raw = await readFileAsync(dayFile(conversationId, day));
      const complete = raw.subarray(0, raw.lastIndexOf(10) + 1);
      buffers.set(day, complete);
      return complete;
    };
    const cursor = (day: string, bytes: Buffer): string => Buffer.from(JSON.stringify({
      scope, day, offset: bytes.length, anchor: cursorAnchor(bytes, bytes.length),
    })).toString('base64url');
    const parseLines = (bytes: Buffer, day: string, maximum: number, newestFirst = false): unknown[] => {
      const items: unknown[] = [];
      let parseErrors = 0;
      const lines = bytes.toString('utf8').split('\n');
      if (newestFirst) lines.reverse();
      for (const line of lines) {
        if (items.length >= maximum) break;
        if (!line) continue;
        try { items.push(JSON.parse(stringifyDiagnostic(JSON.parse(line)))); } catch { parseErrors++; }
      }
      if (parseErrors) slog.warn('invalid JSONL frames skipped', { conversationId, day, parseErrors });
      return items;
    };
    if (after && selectedDays.includes(after.day)) {
      const bytes = await read(after.day);
      if (after.offset <= bytes.length && cursorAnchor(bytes, after.offset) === after.anchor) {
        const items: unknown[] = [];
        let nextCursor = cursor(after.day, bytes);
        for (const day of selectedDays.filter(day => day >= after.day).reverse()) {
          const data = await read(day);
          items.push(...parseLines(data.subarray(day === after.day ? after.offset : 0), day, limit - items.length + 1));
          nextCursor = cursor(day, data);
          if (items.length > limit) break;
        }
        if (items.length <= limit) return { days, items: items.reverse(), cursor: nextCursor, resetRequired: false };
      }
      slog.info('SDK event cursor reset', { conversationId, day: after.day });
    }
    const items: unknown[] = [];
    let nextCursor: string | null = null;
    for (const day of selectedDays) {
      const data = await read(day);
      nextCursor ??= cursor(day, data);
      for (const item of parseLines(data, day, offset + limit - items.length, true)) items.push(item);
      if (items.length >= offset + limit) break;
    }
    return { days, items: items.slice(offset, offset + limit), cursor: nextCursor, resetRequired: true };
  }

  /** Absolute path to the jsonl file for a specific day — for download. */
  filePath(conversationId: string, day: string): string {
    return dayFile(conversationId, day);
  }
}

// ── snapshot reducer ─────────────────────────────────────────────────────

/** Exact primary-agent event types consumed by `applyEventToSnapshot`. */
export const SDK_SNAPSHOT_EVENT_TYPES: readonly [string, ...string[]] = [
  'session.start',
  'session.resume',
  'session.model_change',
  'session.title_changed',
  'session.skills_loaded',
  'session.mcp_servers_loaded',
  'session.mcp_server_status_changed',
  'session.custom_agents_updated',
  'session.usage_info',
  'assistant.turn_start',
  'assistant.idle',
  'session.idle',
  'session.shutdown',
  'assistant.usage',
  'tool.execution_start',
  'tool.execution_complete',
  'session.error',
  'model.call_failure',
  'session.compaction_start',
  'session.compaction_complete',
];

export function applyEventToSnapshot(snap: SdkSnapshot, ev: unknown): void {
  if (!ev || typeof ev !== 'object') return;
  const e = ev as { type?: string; data?: Record<string, unknown>; agentId?: string };
  const type = String(e.type ?? '');
  // Skip sub-agent events from the main session snapshot — the main agent
  // doesn't drive in-process sub-agents (dispatch goes via terminus).
  if (e.agentId) return;

  switch (type) {
    case 'session.start': {
      const d = (e.data ?? {}) as {
        sessionId?: string;
        copilotVersion?: string;
        selectedModel?: string;
        reasoningEffort?: string;
        autoTier?: string;
        startTime?: string;
        context?: { cwd?: string; repository?: string; branch?: string };
      };
      if (d.sessionId) snap.sessionId = d.sessionId;
      if (d.copilotVersion) snap.copilotVersion = d.copilotVersion;
      if (d.selectedModel) snap.model = d.selectedModel;
      snap.autoTier = typeof d.autoTier === 'string' ? d.autoTier : undefined;
      if (d.reasoningEffort) snap.reasoningEffort = d.reasoningEffort;
      if (d.context?.cwd) snap.cwd = d.context.cwd;
      if (d.context?.repository) snap.repository = d.context.repository;
      if (d.context?.branch) snap.branch = d.context.branch;
      snap.sessionStartedAt = d.startTime ? Date.parse(d.startTime) || Date.now() : Date.now();
      // Reset per-session turn counters.
      snap.turn = { turnCount: 0, inFlight: false };
      snap.recentTools = [];
      return;
    }
    case 'session.resume': {
      const d = (e.data ?? {}) as {
        selectedModel?: string;
        autoTier?: string;
        context?: { cwd?: string; repository?: string; branch?: string };
        resumeTime?: string;
      };
      if (d.selectedModel) snap.model = d.selectedModel;
      snap.autoTier = typeof d.autoTier === 'string' ? d.autoTier : undefined;
      if (d.context?.cwd) snap.cwd = d.context.cwd;
      if (d.context?.repository) snap.repository = d.context.repository;
      if (d.context?.branch) snap.branch = d.context.branch;
      snap.sessionStartedAt = d.resumeTime ? Date.parse(d.resumeTime) || Date.now() : Date.now();
      return;
    }
    case 'session.model_change': {
      const d = e.data ?? {};
      if (typeof d.newModel === 'string') snap.model = d.newModel;
      snap.autoTier = typeof d.autoTier === 'string' ? d.autoTier : undefined;
      return;
    }
    case 'session.title_changed': {
      const d = (e.data ?? {}) as { title?: string };
      if (d.title) snap.title = d.title;
      return;
    }
    case 'session.skills_loaded': {
      const d = (e.data ?? {}) as { skills?: SkillInfo[] };
      if (Array.isArray(d.skills)) snap.skills = d.skills.map((s) => ({ ...s }));
      return;
    }
    case 'session.mcp_servers_loaded': {
      const d = (e.data ?? {}) as { servers?: McpServerInfo[] };
      if (Array.isArray(d.servers)) {
        snap.mcpServers = d.servers.map((s) => {
          const entry: McpServerInfo = { ...s };
          if (typeof s.error === 'string' && s.error.length > 0) {
            entry.error = redactDiagnosticText(s.error);
          } else {
            delete entry.error;
          }
          if (typeof s.errorClassification === 'string' && s.errorClassification.length > 0) {
            entry.errorClassification = redactDiagnosticText(s.errorClassification);
          } else {
            delete entry.errorClassification;
          }
          return entry;
        });
      }
      return;
    }
    case 'session.mcp_server_status_changed': {
      const d = (e.data ?? {}) as {
        serverName?: string;
        status?: string;
        error?: unknown;
        errorClassification?: unknown;
      };

      if (!d.serverName) return;

      const sanitizedError =
        typeof d.error === 'string' && d.error.length > 0
          ? redactDiagnosticText(d.error)
          : undefined;
      const sanitizedClassification =
        typeof d.errorClassification === 'string' && d.errorClassification.length > 0
          ? redactDiagnosticText(d.errorClassification)
          : undefined;

      const existing = snap.mcpServers.find((s) => s.name === d.serverName);

      if (existing) {
        existing.status = d.status ?? existing.status;

        if (d.status === 'connected') {
          delete existing.error;
          delete existing.errorClassification;
        } else if (sanitizedError !== undefined || sanitizedClassification !== undefined) {
          if (sanitizedError !== undefined) existing.error = sanitizedError;
          else delete existing.error;
          if (sanitizedClassification !== undefined) existing.errorClassification = sanitizedClassification;
          else delete existing.errorClassification;
        }
      } else {
        snap.mcpServers.push({
          name: d.serverName,
          status: d.status ?? 'unknown',
          ...(d.status !== 'connected' && sanitizedError !== undefined
            ? { error: sanitizedError }
            : {}),
          ...(d.status !== 'connected' && sanitizedClassification !== undefined
            ? { errorClassification: sanitizedClassification }
            : {}),
        });
      }

      return;
    }
    case 'session.custom_agents_updated': {
      const d = (e.data ?? {}) as { agents?: CustomAgentInfo[] };
      if (Array.isArray(d.agents)) snap.customAgents = d.agents.map((a) => ({ ...a }));
      return;
    }
    case 'session.usage_info': {
      const d = (e.data ?? {}) as {
        currentTokens?: number;
        tokenLimit?: number;
        conversationTokens?: number;
        systemTokens?: number;
        toolDefinitionsTokens?: number;
        messagesLength?: number;
      };
      if (typeof d.currentTokens === 'number' && typeof d.tokenLimit === 'number') {
        snap.usage = {
          currentTokens: d.currentTokens,
          tokenLimit: d.tokenLimit,
          conversationTokens: d.conversationTokens,
          systemTokens: d.systemTokens,
          toolDefinitionsTokens: d.toolDefinitionsTokens,
          messagesLength: d.messagesLength ?? 0,
          reportedAt: Date.now(),
        };
      }
      return;
    }
    case 'assistant.turn_start': {
      const d = (e.data ?? {}) as { turnId?: string };
      snap.turn.currentTurnId = d.turnId;
      snap.turn.turnCount += 1;
      snap.turn.inFlight = true;
      return;
    }
    case 'assistant.idle':
    case 'session.idle':
    case 'session.shutdown': {
      snap.turn.inFlight = false;
      return;
    }
    case 'assistant.usage': {
      const d = (e.data ?? {}) as {
        model?: string;
        inputTokens?: number;
        outputTokens?: number;
        cacheReadTokens?: number;
        cacheWriteTokens?: number;
        reasoningTokens?: number;
        cost?: number;
      };
      if (d.model) snap.model = d.model;
      snap.cumulative.inputTokens += d.inputTokens ?? 0;
      snap.cumulative.outputTokens += d.outputTokens ?? 0;
      snap.cumulative.cacheReadTokens += d.cacheReadTokens ?? 0;
      snap.cumulative.cacheWriteTokens += d.cacheWriteTokens ?? 0;
      snap.cumulative.reasoningTokens += d.reasoningTokens ?? 0;
      snap.cumulative.costUsd += typeof d.cost === 'number' ? d.cost : 0;
      snap.cumulative.apiCalls += 1;
      // A successful model call (usage report) supersedes any prior error —
      // otherwise `lastError` stays sticky for the lifetime of the session
      // and the SDK panel keeps surfacing a wedge that's already been
      // recovered. The on-disk JSONL still preserves the historical
      // session.error / model.call_failure events for audit; we only clear
      // the in-memory snapshot's "current banner" field.
      snap.lastError = undefined;
      return;
    }
    case 'tool.execution_start': {
      const d = (e.data ?? {}) as {
        toolCallId?: string;
        toolName?: string;
        mcpServerName?: string;
        turnId?: string;
      };
      if (!d.toolCallId || !d.toolName) return;
      snap.recentTools.unshift({
        toolCallId: d.toolCallId,
        toolName: d.toolName,
        mcpServerName: d.mcpServerName,
        startedAt: Date.now(),
        turnId: d.turnId,
      });
      // Cap to 50.
      if (snap.recentTools.length > 50) snap.recentTools.length = 50;
      return;
    }
    case 'tool.execution_complete': {
      const d = (e.data ?? {}) as {
        toolCallId?: string;
        success?: boolean;
        error?: { message?: string };
      };
      if (!d.toolCallId) return;
      const t = snap.recentTools.find((x) => x.toolCallId === d.toolCallId);
      if (t) {
        t.finishedAt = Date.now();
        t.success = d.success;
        t.errorMessage = d.error?.message;
      }
      return;
    }
    case 'session.error': {
      const d = (e.data ?? {}) as { message?: string; errorType?: string };
      snap.lastError = {
        message: d.message ?? '(no message)',
        at: Date.now(),
        kind: d.errorType ?? 'session.error',
      };
      return;
    }
    case 'model.call_failure': {
      const d = (e.data ?? {}) as { errorMessage?: string; model?: string; statusCode?: number };
      snap.lastError = {
        message: d.errorMessage ?? '(no message)',
        at: Date.now(),
        kind: 'model.call_failure',
        statusCode: d.statusCode,
        model: d.model,
      };
      return;
    }
    case 'session.compaction_start': {
      const d = (e.data ?? {}) as { currentTokens?: number; trigger?: string };
      snap.lastCompaction = {
        startedAt: Date.now(),
        tokensBefore: d.currentTokens,
        trigger: d.trigger,
      };
      return;
    }
    case 'session.compaction_complete': {
      const d = (e.data ?? {}) as {
        preCompactionTokens?: number;
        postCompactionTokens?: number;
        trigger?: string;
        success?: boolean;
        error?: { message?: string } | string;
      };
      // A completion can arrive without the matching start (restart, missed
      // frame). Record it anyway rather than dropping the only evidence that
      // the context was truncated — but leave `startedAt` undefined, and only
      // inherit a start that is still OPEN. Inheriting an already-completed
      // record would attribute the previous compaction's start time, trigger
      // and tokens to this one.
      const open = snap.lastCompaction && snap.lastCompaction.completedAt === undefined
        ? snap.lastCompaction
        : {};
      const errorMessage = typeof d.error === 'string' ? d.error : d.error?.message;
      snap.lastCompaction = {
        ...open,
        completedAt: Date.now(),
        tokensBefore: d.preCompactionTokens ?? open.tokensBefore,
        tokensAfter: d.postCompactionTokens,
        trigger: d.trigger ?? open.trigger,
        success: typeof d.success === 'boolean' ? d.success : (errorMessage ? false : undefined),
        error: errorMessage,
      };
      return;
    }
    default:
      return;
  }
}
