// JSONL logger — writes structured lines to <logDir>/twin-<YYYYMMDD>.jsonl AND
// echoes a one-liner to console. The intent is post-mortem grep-ability.
//
// Exports BOTH the legacy `log.info/warn/error` simple sink (used by the
// portal / auth / relay-client / server boot) AND the `getLogger(component)`
// API copied over from twin-main (used by the orchestrator / repos / web UI).
//
// Rotates at LOG_LIMITS.fileBytes or UTC midnight, keeping bounded archives.

import {
  appendFileSync,
  existsSync,
  mkdirSync,
  readdirSync,
  renameSync,
  statSync,
  unlinkSync,
} from 'node:fs';
import { basename, join, resolve } from 'node:path';
import { cwd } from 'node:process';
import { redactDiagnosticText, stringifyDiagnostic } from './diagnostic-redaction.js';

export type LogLevel = 'debug' | 'info' | 'warn' | 'error';

export const LOG_LIMITS = Object.freeze({
  fileBytes: 8 * 1024 * 1024,
  archiveBytes: 56 * 1024 * 1024,
  archiveFiles: 7,
  recordBytes: 64 * 1024,
});

const LOGGER_FILE_RE = /^twin-(\d{8})(?:-(\d+))?\.jsonl$/;
const PREVIEW_MAX_CHARS = 8192;
const WRITE_ERROR_THROTTLE_MS = 10_000;

// Default log dir — used until configureLogDir() is called. Tests / CI / the
// `--data` CLI flag will replace this at boot.
let LOG_DIR = join(cwd(), 'data', 'logs');
try { mkdirSync(LOG_DIR, { recursive: true }); } catch { /* ignore */ }
let lastLogFile = '';
let lastWriteErrorAt = 0;
let lastWriteErrorMsg = '';

/**
 * Reconfigure where structured log lines land. Called by index.ts after
 * the --data flag is parsed so logs sit next to the per-port config.
 */
export function configureLogDir(dir: string): void {
  LOG_DIR = resolve(dir);
  lastLogFile = '';
  lastWriteErrorAt = 0;
  lastWriteErrorMsg = '';
  try {
    mkdirSync(LOG_DIR, { recursive: true });
    const todayFile = fileForToday();
    lastLogFile = todayFile;
    enforceRetention(todayFile);
  } catch (err) {
    reportWriteError(err);
  }
}

function utcDateStamp(d = new Date()): string {
  const yyyy = d.getUTCFullYear();
  const mm = String(d.getUTCMonth() + 1).padStart(2, '0');
  const dd = String(d.getUTCDate()).padStart(2, '0');
  return `${yyyy}${mm}${dd}`;
}

function fileForToday(): string {
  return join(LOG_DIR, `twin-${utcDateStamp()}.jsonl`);
}

function existingFileSize(filePath: string): number {
  try {
    return statSync(filePath).size;
  } catch (err) {
    if ((err as NodeJS.ErrnoException).code === 'ENOENT') return 0;
    throw err;
  }
}

function safePreview(text: string): string {
  if (text.length <= PREVIEW_MAX_CHARS) return text;
  let end = PREVIEW_MAX_CHARS;
  const code = text.charCodeAt(end - 1);
  if (code >= 0xd800 && code <= 0xdbff) end--;
  return text.slice(0, end);
}

function nextArchivePath(activePath: string): string {
  const stem = basename(activePath, '.jsonl');
  const prefix = `${stem}-`;
  let maxIndex = 0;
  try {
    for (const entry of readdirSync(LOG_DIR, { withFileTypes: true })) {
      if (!entry.isFile() || !entry.name.startsWith(prefix) || !entry.name.endsWith('.jsonl')) continue;
      const suffix = entry.name.slice(prefix.length, -'.jsonl'.length);
      if (/^\d+$/.test(suffix)) {
        const index = Number(suffix);
        if (index > maxIndex) maxIndex = index;
      }
    }
  } catch { /* fallback to index 1 */ }
  let index = maxIndex + 1;
  let candidate = join(LOG_DIR, `${stem}-${index}.jsonl`);
  while (existsSync(candidate)) {
    index++;
    candidate = join(LOG_DIR, `${stem}-${index}.jsonl`);
  }
  return candidate;
}

interface LoggerArchive {
  path: string;
  date: string;
  seq: number;
  mtimeMs: number;
  size: number;
}

function pruneArchives(activePath: string): void {
  const activeName = basename(activePath);
  let entries;
  try {
    entries = readdirSync(LOG_DIR, { withFileTypes: true });
  } catch {
    return;
  }
  const archives: LoggerArchive[] = [];
  let totalBytes = 0;
  for (const entry of entries) {
    if (!entry.isFile() || entry.name === activeName) continue;
    const match = LOGGER_FILE_RE.exec(entry.name);
    if (!match) continue;
    const filePath = join(LOG_DIR, entry.name);
    try {
      const st = statSync(filePath);
      archives.push({
        path: filePath,
        date: match[1],
        seq: match[2] ? Number(match[2]) : Number.MAX_SAFE_INTEGER,
        mtimeMs: st.mtimeMs,
        size: st.size,
      });
      totalBytes += st.size;
    } catch {
      /* vanished or inaccessible — skip */
    }
  }
  if (archives.length <= LOG_LIMITS.archiveFiles && totalBytes <= LOG_LIMITS.archiveBytes) return;
  archives.sort((a, b) =>
    (a.mtimeMs - b.mtimeMs)
    || a.date.localeCompare(b.date)
    || (a.seq - b.seq));
  let remainingFiles = archives.length;
  for (const archive of archives) {
    if (remainingFiles <= LOG_LIMITS.archiveFiles && totalBytes <= LOG_LIMITS.archiveBytes) break;
    try {
      unlinkSync(archive.path);
      remainingFiles--;
      totalBytes -= archive.size;
    } catch {
      /* skip locked/vanished file without aborting cleanup */
    }
  }
}

// ponytail: single-process best-effort rotation without a cross-process lockfile;
// add a lockfile if multi-process writers ever share one logsDir concurrently.
function rotateActiveFile(activePath: string): void {
  const archivePath = nextArchivePath(activePath);
  try {
    renameSync(activePath, archivePath);
  } catch (err) {
    if ((err as NodeJS.ErrnoException).code !== 'ENOENT') throw err;
  }
  pruneArchives(activePath);
}

function enforceRetention(activePath: string): void {
  if (existingFileSize(activePath) >= LOG_LIMITS.fileBytes) {
    rotateActiveFile(activePath);
  } else {
    pruneArchives(activePath);
  }
}

function tsIso(): string {
  return new Date().toISOString();
}

/** Local wall-clock timestamp for the console prefix, e.g. `2026-06-14 18:36:17.939`.
 *  The JSONL file keeps the UTC ISO `ts`; the console gets local time so an
 *  operator reading stdout sees their own clock. */
function tsLocalPrefix(): string {
  const d = new Date();
  const p = (n: number, w = 2) => String(n).padStart(w, '0');
  return `${d.getFullYear()}-${p(d.getMonth() + 1)}-${p(d.getDate())} `
    + `${p(d.getHours())}:${p(d.getMinutes())}:${p(d.getSeconds())}.${p(d.getMilliseconds(), 3)}`;
}

function shouldWriteDebug(): boolean {
  return process.env.TWIN_LOG_DEBUG === '1';
}

type ConsoleStreamName = 'stdout' | 'stderr';

const consoleBroken: Record<ConsoleStreamName, boolean> = {
  stdout: false,
  stderr: false,
};

let reportingProcessError = false;

function markConsoleBroken(stream: ConsoleStreamName, err?: unknown): void {
  if (consoleBroken[stream]) return;
  consoleBroken[stream] = true;
  const e = err as NodeJS.ErrnoException | undefined;
  writeLine(stringifyDiagnostic({
    ts: tsIso(),
    level: 'warn',
    component: 'log',
    msg: 'console output unavailable; disabling console echo',
    stream,
    ...(e?.code ? { code: e.code } : {}),
    ...(err !== undefined ? { message: e?.message ?? String(err) } : {}),
  }), true);
}

function isConsoleUsable(stream: ConsoleStreamName): boolean {
  if (consoleBroken[stream]) return false;
  const target = stream === 'stdout' ? process.stdout : process.stderr;
  if (!target || target.destroyed || target.writableEnded || !target.writable) {
    markConsoleBroken(stream);
    return false;
  }
  return true;
}

function writeConsole(stream: ConsoleStreamName, fn: () => void): void {
  if (!isConsoleUsable(stream)) return;
  try {
    fn();
  } catch (err) {
    markConsoleBroken(stream, err);
  }
}

// Catch broken-pipe / closed-stream errors on stdout/stderr so they disable
// console echo instead of escalating to uncaughtException and recursing.
for (const [name, stream] of [['stdout', process.stdout], ['stderr', process.stderr]] as const) {
  stream?.on('error', (err) => {
    markConsoleBroken(name, err);
  });
}

function reportWriteError(err: unknown, silentOnError = false): void {
  if (silentOnError) return;
  const msg = (err as Error)?.message ?? String(err);
  const now = Date.now();
  if (msg === lastWriteErrorMsg && Math.abs(now - lastWriteErrorAt) < WRITE_ERROR_THROTTLE_MS) return;
  lastWriteErrorMsg = msg;
  lastWriteErrorAt = now;
  writeConsole('stderr', () => console.error('[log] write failed:', redactDiagnosticText(msg)));
}

function writeLine(line: string, silentOnError = false): void {
  try {
    let payload = line + '\n';
    let payloadBytes = Buffer.byteLength(payload, 'utf8');
    if (payloadBytes > LOG_LIMITS.recordBytes) {
      payload = JSON.stringify({
        ts: tsIso(),
        level: 'warn',
        component: 'log',
        msg: 'Oversized log record truncated',
        originalBytes: payloadBytes,
        preview: safePreview(line),
      }) + '\n';
      payloadBytes = Buffer.byteLength(payload, 'utf8');
    }
    const target = fileForToday();
    if (target !== lastLogFile) {
      mkdirSync(LOG_DIR, { recursive: true });
      lastLogFile = target;
      enforceRetention(target);
    }
    const currentSize = existingFileSize(target);
    if (currentSize > 0 && currentSize + payloadBytes > LOG_LIMITS.fileBytes) {
      rotateActiveFile(target);
    }
    appendFileSync(target, payload, 'utf8');
  } catch (err) {
    if ((err as NodeJS.ErrnoException)?.code === 'ENOENT') lastLogFile = '';
    reportWriteError(err, silentOnError);
  }
}

// Fields that carry diagnostic payloads (errors, package specs, recovery
// hints, stderr) get a much higher cap in the console one-liner so we never
// truncate the part the operator needs — e.g. issue #42's `@github/copilot@…`
// version was being cut mid-token at 120 chars. The JSONL row always keeps the
// full value unless the record exceeds LOG_LIMITS.recordBytes; this only
// affects the human-readable stdout line.
const LONG_FIELD_CAP = 1000;
const LONG_FIELDS = new Set([
  'err', 'error', 'spec', 'stderr', 'fix', 'recover', 'recovery', 'detail',
]);

function summarize(extra: Record<string, unknown>): string {
  const parts: string[] = [];
  for (const [k, v] of Object.entries(extra)) {
    const cap = LONG_FIELDS.has(k) ? LONG_FIELD_CAP : 120;
    let val: string;
    if (v === null || v === undefined) val = String(v);
    else if (typeof v === 'string') val = v.length > cap ? v.slice(0, cap) + '…' : v;
    else if (typeof v === 'number' || typeof v === 'boolean') val = String(v);
    else val = JSON.stringify(v).slice(0, cap);
    parts.push(`${k}=${val}`);
  }
  return parts.join(' ');
}

export interface Logger {
  debug(msg: string, extra?: Record<string, unknown>): void;
  info(msg: string, extra?: Record<string, unknown>): void;
  warn(msg: string, extra?: Record<string, unknown>): void;
  error(msg: string, extra?: Record<string, unknown>): void;
  child(extraContext: Record<string, unknown>): Logger;
}

function emit(component: string, fixed: Record<string, unknown>, level: LogLevel, msg: string, extra?: Record<string, unknown>): void {
  if (level === 'debug' && !shouldWriteDebug()) return;
  const merged = JSON.parse(stringifyDiagnostic({ ...fixed, ...(extra || {}) })) as Record<string, unknown>;
  msg = redactDiagnosticText(msg);
  component = redactDiagnosticText(component);
  const row = { ts: tsIso(), level, component, msg, ...merged };
  writeLine(stringifyDiagnostic(row));
  const stream: ConsoleStreamName = level === 'error' || level === 'warn' ? 'stderr' : 'stdout';
  if (!isConsoleUsable(stream)) return;
  const oneLiner = `${tsLocalPrefix()} [${level}] ${component} ${msg}` + (Object.keys(merged).length > 0 ? ` ${summarize(merged)}` : '');
  writeConsole(stream, () => {
    if (level === 'error') console.error(oneLiner);
    else if (level === 'warn') console.warn(oneLiner);
    else console.log(oneLiner);
  });
}

/**
 * Guard process-level error handlers against recursive faults raised while
 * logging the error (e.g. broken stderr pipes or throwing error getters).
 */
export function createProcessErrorHandler(
  logger: Pick<Logger, 'error'>,
  kind: 'unhandledRejection' | 'uncaughtException',
): (reason: unknown) => void {
  return (reason: unknown) => {
    if (reportingProcessError) return;
    reportingProcessError = true;
    try {
      const err = reason instanceof Error ? reason : new Error(String(reason));
      logger.error(kind, { message: err.message, stack: err.stack });
      writeConsole('stderr', () => {
        // eslint-disable-next-line no-console
        console.error(`[fatal] ${kind}:`, redactDiagnosticText(err.stack ?? err.message));
      });
    } catch {
      // Never recurse if logging itself fails while handling a process error.
    } finally {
      reportingProcessError = false;
    }
  };
}

export function getLogger(component: string, fixed: Record<string, unknown> = {}): Logger {
  return {
    debug: (msg, extra) => emit(component, fixed, 'debug', msg, extra),
    info: (msg, extra) => emit(component, fixed, 'info', msg, extra),
    warn: (msg, extra) => emit(component, fixed, 'warn', msg, extra),
    error: (msg, extra) => emit(component, fixed, 'error', msg, extra),
    child: (extraContext) => getLogger(component, { ...fixed, ...extraContext }),
  };
}

// Legacy simple-sink API used by the existing portal / auth / relay code.
// Routes to the same JSONL file under component='app' so structured grep
// still finds it.
export const log = {
  debug: (m: string, f?: Record<string, unknown>) => emit('app', {}, 'debug', m, f),
  info: (m: string, f?: Record<string, unknown>) => emit('app', {}, 'info', m, f),
  warn: (m: string, f?: Record<string, unknown>) => emit('app', {}, 'warn', m, f),
  error: (m: string, f?: Record<string, unknown>) => emit('app', {}, 'error', m, f),
};

/** Compact summary of an SDK frame for logging. */
export function summarizeSdkMessage(msg: unknown): Record<string, unknown> {
  if (!msg || typeof msg !== 'object') return { raw: String(msg) };
  const m = msg as Record<string, unknown>;
  const type = String(m.type ?? '?');
  const subtype = m.subtype ? `${type}/${m.subtype}` : type;
  const out: Record<string, unknown> = { type: subtype };
  if (type === 'system' && m.subtype === 'init') {
    out.session_id = m.session_id;
    out.model = m.model;
  } else if (type === 'assistant' && m.message && typeof m.message === 'object') {
    const content = ((m.message as Record<string, unknown>).content || []) as Array<Record<string, unknown>>;
    const tools = content.filter((b) => b.type === 'tool_use').map((b) => b.name);
    const text = content.filter((b) => b.type === 'text').map((b) => String(b.text || '')).join('').slice(0, 200);
    if (tools.length > 0) out.tools = tools;
    if (text) out.text = text;
  } else if (type === 'user' && m.message && typeof m.message === 'object') {
    const content = ((m.message as Record<string, unknown>).content || []) as Array<Record<string, unknown>>;
    const results = content.filter((b) => b.type === 'tool_result');
    if (results.length > 0) out.tool_results = results.length;
  } else if (type === 'result') {
    out.subtype = m.subtype;
    out.usage = m.usage;
    if (m.total_cost_usd) out.cost = m.total_cost_usd;
  }
  return out;
}

