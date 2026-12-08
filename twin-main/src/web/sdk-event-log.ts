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

import { mkdirSync, appendFile, readdir, readdirSync, readFile, readFileSync, stat, writeFile, existsSync } from 'node:fs';
import { promisify } from 'node:util';
import { join, resolve, sep } from 'node:path';
import { createHash } from 'node:crypto';
import { REPO_DATA_DIR } from '../config.js';
import { getLogger } from '../log.js';
import { stringifyDiagnostic } from '../diagnostic-redaction.js';

const appendFileAsync = promisify(appendFile);
const readdirAsync = promisify(readdir);
const readFileAsync = promisify(readFile);
const statAsync = promisify(stat);
const writeFileAsync = promisify(writeFile);

const slog = getLogger('sdk-event-log');

function logRoot(): string {
  const root = join(REPO_DATA_DIR, 'sdk-events');
  try { mkdirSync(root, { recursive: true }); } catch { /* ignore */ }
  return root;
}

// ── snapshot shape (what the UI summary header consumes) ─────────────────

export interface McpServerInfo {
  name: string;
  status: string;
  source?: string;
  error?: string;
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

function ensureDir(path: string): void {
  try { mkdirSync(path, { recursive: true }); } catch { /* ignore */ }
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

function cursorAnchor(bytes: Buffer, offset: number): string {
  return createHash('sha256').update(bytes.subarray(Math.max(0, offset - 128), offset)).digest('hex');
}

// ── writer ────────────────────────────────────────────────────────────────

interface QueueEntry {
  conversationId: string;
  line: string;
}

export class SdkEventLog {
  private snapshots = new Map<string, SdkSnapshot>();
  /** Per-conversation FIFO of pending writes, serialized so we never
   *  interleave bytes on the same file descriptor. */
  private queues = new Map<string, Promise<void>>();
  /** Per-conversation pending snapshot-persist timer handle. We coalesce
   *  multiple appends within ~300ms into a single _snapshot.json write. */
  private persistTimers = new Map<string, NodeJS.Timeout>();
  /** Snapshot persistence debounce window (ms). Picked to keep us well
   *  under the typical inter-event delay during a turn while still
   *  batching the burst of synchronous events at session.start. */
  private static readonly PERSIST_DEBOUNCE_MS = 300;

  /**
   * Append a raw SDK SessionEvent + update the in-memory snapshot.
   *
   * Never throws — IO failures are logged and dropped so the agent loop is
   * insulated from debug-only failures.
   */
  append(conversationId: string, event: unknown): void {
    event = JSON.parse(stringifyDiagnostic({ event })).event;
    // Update the in-memory snapshot synchronously so callers reading the
    // snapshot right after returning see the new state.
    const snap = this.getOrCreate(conversationId);
    snap.totalEvents += 1;
    snap.lastEventAt = Date.now();
    try { applyEventToSnapshot(snap, event); }
    catch (err) { slog.warn('snapshot apply threw', { err: (err as Error).message }); }

    // Serialize bytes to disk through a per-conv promise chain.
    const line = JSON.stringify({ wallTime: new Date().toISOString(), event }) + '\n';
    const path = dayFile(conversationId, utcDayKey());
    ensureDir(convDir(conversationId));
    const prev = this.queues.get(conversationId) ?? Promise.resolve();
    const next = prev
      .catch(() => { /* prior error already logged */ })
      .then(() => appendFileAsync(path, line, 'utf8'))
      .catch((err) => {
        slog.error('append failed', {
          conversationId,
          err: (err as Error).message,
          path,
        });
      });
    this.queues.set(conversationId, next);

    // Schedule a debounced snapshot persist. This is fire-and-forget — the
    // JSONL line is the source of truth; _snapshot.json is just a warm
    // start cache so we don't have to replay every line at boot.
    this.scheduleSnapshotPersist(conversationId);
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
    ensureDir(convDir(conversationId));
    try {
      await writeFileAsync(path, stringifyDiagnostic(snap, 2), 'utf8');
    } catch (err) {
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
        if (!f.endsWith('.jsonl')) continue;
        try {
          const st = await statAsync(join(dir, f));
          days.push({ day: f.slice(0, -'.jsonl'.length), size: st.size });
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
      if (Array.isArray(d.servers)) snap.mcpServers = d.servers.map((s) => ({ ...s }));
      return;
    }
    case 'session.mcp_server_status_changed': {
      const d = (e.data ?? {}) as { serverName?: string; status?: string };
      if (!d.serverName) return;
      const existing = snap.mcpServers.find((s) => s.name === d.serverName);
      if (existing) existing.status = d.status ?? existing.status;
      else snap.mcpServers.push({ name: d.serverName, status: d.status ?? 'unknown' });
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
