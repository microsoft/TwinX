// Smoke test for sdk-transcript-repair against the real wedged session
// (or any sessionId passed on the command line). Operates on a COPY so
// the original is never touched.
//
// Usage:
//   node scripts/test-transcript-repair.mjs <sessionId>
//
// Exits 0 if the repair is a no-op (healthy file) or completes
// successfully; 1 if anything blows up. Prints a verbose summary.

import { promises as fs } from 'node:fs';
import { existsSync } from 'node:fs';
import { homedir, tmpdir } from 'node:os';
import { join } from 'node:path';
import { fileURLToPath } from 'node:url';

const repairMod = await import(
  new URL('../dist/agent/sdk-transcript-repair.js', import.meta.url).href
);

const sessionId = process.argv[2];
if (!sessionId) {
  console.error('usage: node scripts/test-transcript-repair.mjs <sessionId>');
  process.exit(2);
}

const realDir = join(homedir(), '.copilot', 'session-state', sessionId);
const realFile = join(realDir, 'events.jsonl');
if (!existsSync(realFile)) {
  console.error(`no events.jsonl for ${sessionId} at ${realFile}`);
  process.exit(2);
}

// Copy the session dir into a temp location with the SAME session-id
// path so the repair function (which uses ~/.copilot/...) can find it.
// Easier: just temporarily redirect HOME.
const sandbox = await fs.mkdtemp(join(tmpdir(), 'twin-repair-test-'));
const sandboxDir = join(sandbox, '.copilot', 'session-state', sessionId);
await fs.mkdir(sandboxDir, { recursive: true });
await fs.copyFile(realFile, join(sandboxDir, 'events.jsonl'));
console.log(`[sandbox] copied to ${sandboxDir}`);

const originalHome = process.env.HOME;
const originalUserprofile = process.env.USERPROFILE;
process.env.HOME = sandbox;
process.env.USERPROFILE = sandbox;

// Stub logger that prints structured lines.
const stub = (level) => (msg, ctx) => {
  const stamp = new Date().toISOString();
  console.log(`[${stamp}] [${level}] ${msg}`, ctx ?? '');
};
const log = {
  info: stub('info'),
  warn: stub('warn'),
  error: stub('error'),
  debug: stub('debug'),
  child: () => log,
};

try {
  // Quickly sanity-check pure repairEvents on the same bytes too.
  const raw = await fs.readFile(realFile, 'utf8');
  const events = raw.split('\n').filter(Boolean).map((l) => JSON.parse(l));
  console.log(`[load] read ${events.length} events from real file`);
  const { events: repaired, repairs } = repairMod.repairEvents(events);
  console.log(`[pure] repairEvents: in=${events.length} out=${repaired.length} repairs=${repairs.length}`);
  if (repairs.length > 0) {
    const histogram = repairs.reduce((acc, r) => { acc[r.kind] = (acc[r.kind] ?? 0) + 1; return acc; }, {});
    console.log(`[pure] repair histogram:`, histogram);
    console.log(`[pure] first 5 repairs:`);
    for (const r of repairs.slice(0, 5)) console.log('   ', JSON.stringify(r));
  }

  // Now exercise the file-IO path through the sandbox.
  const result = await repairMod.repairSessionTranscript(sessionId, log);
  console.log('[file] result:', {
    changed: result.changed,
    eventsRead: result.eventsRead,
    eventsWritten: result.eventsWritten,
    repairs: result.repairs.length,
    backupPath: result.backupPath,
    skipped: result.skipped,
  });

  if (result.changed) {
    // Verify the rewritten file parses and matches what repairEvents
    // produced when run on the raw bytes.
    const newRaw = await fs.readFile(join(sandboxDir, 'events.jsonl'), 'utf8');
    const newEvents = newRaw.split('\n').filter(Boolean).map((l) => JSON.parse(l));
    if (newEvents.length !== repaired.length) {
      console.error(`[verify] MISMATCH: file rewrite has ${newEvents.length} events, expected ${repaired.length}`);
      process.exit(1);
    }
    console.log(`[verify] rewritten file parses cleanly, ${newEvents.length} events`);
    // Verify backup exists and matches original.
    const backupExists = existsSync(result.backupPath);
    if (!backupExists) {
      console.error(`[verify] MISSING backup at ${result.backupPath}`);
      process.exit(1);
    }
    const backupRaw = await fs.readFile(result.backupPath, 'utf8');
    if (backupRaw !== raw) {
      console.error('[verify] backup content does NOT match original');
      process.exit(1);
    }
    console.log(`[verify] backup at ${result.backupPath} matches original (${backupRaw.length} bytes)`);

    // Walk the rewritten file with a simple verifier — every tool_use
    // should be matched by a tool_result before the next assistant.message.
    const stillOrphaned = [];
    const open = new Map();
    for (const ev of newEvents) {
      if (ev.type === 'assistant.message' && Array.isArray(ev.data?.toolRequests) && ev.data.toolRequests.length > 0) {
        for (const [callId] of open) stillOrphaned.push(callId);
        open.clear();
        for (const tr of ev.data.toolRequests) open.set(tr.toolCallId, tr.name);
      } else if (ev.type === 'tool.execution_complete' && ev.data?.toolCallId) {
        open.delete(ev.data.toolCallId);
      }
    }
    if (stillOrphaned.length > 0) {
      console.error('[verify] FAIL: still-orphaned tool_use callIds after repair:', stillOrphaned);
      process.exit(1);
    }
    console.log('[verify] OK: no remaining orphans relative to subsequent assistant.message events');

    // Re-running the repair on the patched file should be a no-op.
    const second = await repairMod.repairSessionTranscript(sessionId, log);
    if (second.changed) {
      console.error('[verify] FAIL: second-pass repair was not a no-op:', second);
      process.exit(1);
    }
    console.log('[verify] OK: second-pass repair is a no-op (idempotent)');
  } else {
    console.log('[file] no repair needed (healthy)');
  }
} finally {
  process.env.HOME = originalHome;
  process.env.USERPROFILE = originalUserprofile;
  // Leave sandbox in place for manual inspection.
  console.log(`[sandbox] left at ${sandbox} (delete manually if not needed)`);
}

console.log('[done] OK');
