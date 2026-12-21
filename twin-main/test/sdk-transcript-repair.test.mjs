// Copyright (c) Microsoft Corporation.
// Licensed under the MIT License.

import { test } from 'node:test';
import assert from 'node:assert/strict';
import { promises as fs } from 'node:fs';
import { tmpdir } from 'node:os';
import { join } from 'node:path';
import { Readable, Writable } from 'node:stream';
import {
  DEFAULT_MAX_TRANSCRIPT_BACKUPS,
  LARGE_TRANSCRIPT_WARN_BYTES,
  MAX_VERIFIED_PREFIX_CACHE_ENTRIES,
  SCAN_HIGH_WATER_MARK,
  repairSessionTranscript,
  sessionDirFor,
} from '../dist/agent/sdk-transcript-repair.js';
import { ConversationWorker, SESSION_INIT_TIMEOUT_CODE } from '../dist/agent/worker.js';

const sessionId = 'synthetic-recovery';
const request = (callId, overrides = {}) => ({
  type: 'assistant.message',
  timestamp: '2026-01-01T00:00:00Z',
  data: {
    toolRequests: [{ toolCallId: callId, name: 'stateful_tool' }],
    model: 'synthetic-model',
    interactionId: 'interaction',
    turnId: 'turn',
    ...overrides,
  },
});
const completion = (callId) => ({
  type: 'tool.execution_complete',
  data: { toolCallId: callId, success: true, result: { content: 'actual result' } },
});
const user = { type: 'user.message', data: { content: 'next input' } };
const encode = (events) => events.map((event) => JSON.stringify(event)).join('\n') + '\n';

function logger(onWarning = () => {}) {
  const entries = [];
  const log = {
    debug() {},
    info(message, context) { entries.push({ message, context }); },
    warn(message, context) { entries.push({ message, context }); onWarning(message, context); },
    error(message, context) { entries.push({ message, context }); },
    child() { return log; },
  };
  return { log, entries };
}

async function fixture(t, raw = '') {
  const root = await fs.mkdtemp(join(tmpdir(), 'twin-repair-'));
  t.after(() => fs.rm(root, { recursive: true, force: true }));
  const dir = sessionDirFor(sessionId, root);
  await fs.mkdir(dir, { recursive: true });
  const file = join(dir, 'events.jsonl');
  await fs.writeFile(file, raw);
  return {
    root,
    dir,
    file,
    run: (log = logger().log, options) => repairSessionTranscript(sessionId, log, root, options),
  };
}

test('healthy append-only resumes scan only newly appended tail bytes with 1 MiB highWaterMark', async (t) => {
  const pad = (tag) => ({ type: 'session.info', data: { tag, payload: 'p'.repeat(4096) } });
  const initial = encode([request('a'), completion('a'), pad('head'), pad('mid'), pad('tail')]);
  const f = await fixture(t, initial);
  const initialBytes = Buffer.byteLength(initial);

  const streamCalls = [];
  const originalOpen = fs.open.bind(fs);
  t.mock.method(fs, 'open', async (...args) => {
    const handle = await originalOpen(...args);
    if (String(args[0]) === f.file && args[1] === 'r') {
      const origCreateReadStream = handle.createReadStream.bind(handle);
      handle.createReadStream = (opts) => {
        streamCalls.push(opts);
        return origCreateReadStream(opts);
      };
    }
    return handle;
  });

  // 1. Cold full scan populates verified-prefix cache with 1 MiB highWaterMark.
  const first = await f.run();
  assert.equal(first.changed, false);
  assert.equal(first.skipped, undefined);
  assert.equal(first.scanMode, 'full');
  assert.equal(first.incremental, undefined);
  assert.equal(first.eventsRead, 5);
  assert.equal(first.bytesScanned, initialBytes);
  assert.equal(streamCalls.length, 1);
  assert.equal(streamCalls[0].highWaterMark, SCAN_HIGH_WATER_MARK);
  assert.equal(streamCalls[0].start, undefined);

  // 2. Re-scan with zero appended bytes verifies anchors without opening a read stream.
  const cached = await f.run();
  assert.equal(cached.changed, false);
  assert.equal(cached.scanMode, 'cached');
  assert.equal(cached.incremental, true);
  assert.equal(cached.eventsRead, 5);
  assert.equal(cached.bytesScanned, 0);
  assert.equal(streamCalls.length, 1);

  // 3. Append healthy events -> incremental scan starts exactly at initialBytes.
  const append1 = encode([request('b'), completion('b'), user]);
  await fs.appendFile(f.file, append1);
  const inc1 = await f.run();
  assert.equal(inc1.changed, false);
  assert.equal(inc1.scanMode, 'incremental');
  assert.equal(inc1.incremental, true);
  assert.equal(inc1.eventsRead, 8);
  assert.equal(inc1.eventsWritten, 8);
  assert.equal(inc1.bytesScanned, Buffer.byteLength(append1));
  assert.equal(streamCalls.length, 2);
  assert.equal(streamCalls[1].start, initialBytes);
  assert.equal(streamCalls[1].highWaterMark, SCAN_HIGH_WATER_MARK);

  // 4. Subsequent append advances verified prefix to initialBytes + append1.
  const append2 = encode([request('c'), completion('c')]);
  await fs.appendFile(f.file, append2);
  const inc2 = await f.run();
  assert.equal(inc2.changed, false);
  assert.equal(inc2.scanMode, 'incremental');
  assert.equal(inc2.eventsRead, 10);
  assert.equal(inc2.bytesScanned, Buffer.byteLength(append2));
  assert.equal(streamCalls.length, 3);
  assert.equal(streamCalls[2].start, initialBytes + Buffer.byteLength(append1));

  // 5. Appending an unterminated line scans incrementally but does not advance cached boundary past it.
  const partialLine = JSON.stringify({ type: 'session.info', data: { tag: 'unterminated' } });
  await fs.appendFile(f.file, partialLine);
  const incPartial = await f.run();
  assert.equal(incPartial.changed, false);
  assert.equal(incPartial.scanMode, 'incremental');
  assert.equal(incPartial.eventsRead, 11);
  await fs.appendFile(f.file, '\n');
  const incCompleted = await f.run();
  assert.equal(incCompleted.changed, false);
  assert.equal(incCompleted.scanMode, 'incremental');
  assert.equal(incCompleted.eventsRead, 11);
  assert.equal(streamCalls.at(-1).start, initialBytes + Buffer.byteLength(append1) + Buffer.byteLength(append2));
});

test('verified-prefix cache strictly falls back to full two-phase scan on tail repair, parse error, in-place edit, truncation, and inode change', async (t) => {
  const pad = (tag, ch = 'a') => ({ type: 'session.info', data: { tag, payload: ch.repeat(4096) } });

  // A. Tail orphan repair falls back to full two-pass backup + atomic rewrite.
  {
    const prefix = encode([request('ok'), completion('ok'), pad('p1')]);
    const f = await fixture(t, prefix);
    assert.equal((await f.run()).scanMode, 'full');
    const tail = encode([request('tail-orphan'), user]);
    await fs.appendFile(f.file, tail);
    const repaired = await f.run();
    assert.equal(repaired.changed, true);
    assert.equal(repaired.scanMode, 'full');
    assert.equal(repaired.eventsRead, 5);
    assert.equal(repaired.eventsWritten, 6);
    assert.deepEqual(repaired.repairs.map((r) => [r.callId, r.kind]), [
      ['tail-orphan', 'missing-completion-before-user-message'],
    ]);
    assert.equal(await fs.readFile(repaired.backupPath, 'utf8'), prefix + tail);
    const followUp = await f.run();
    assert.equal(followUp.changed, false);
    assert.equal(followUp.scanMode, 'full');
  }

  // B. Tail parse error falls back to full scan and leaves original untouched.
  {
    const prefix = encode([request('ok'), completion('ok')]);
    const f = await fixture(t, prefix);
    assert.equal((await f.run()).scanMode, 'full');
    const brokenTail = '{"unfinished":';
    await fs.appendFile(f.file, brokenTail);
    const res = await f.run();
    assert.equal(res.changed, false);
    assert.equal(res.skipped, 'parse-error');
    assert.equal(res.scanMode, undefined);
    assert.equal(await fs.readFile(f.file, 'utf8'), prefix + brokenTail);
    assert.deepEqual(await fs.readdir(f.dir), ['events.jsonl']);
  }

  // C. In-place mutation (head, middle, tail) breaks anchors and forces full scan.
  for (const region of ['head', 'mid', 'tail']) {
    const initial = encode([pad('head', 'h'), pad('mid1', 'm'), pad('mid2', 'n'), pad('tail', 't')]);
    const f = await fixture(t, initial);
    const size = Buffer.byteLength(initial);
    assert.equal((await f.run()).scanMode, 'full');

    const fh = await fs.open(f.file, 'r+');
    try {
      const targetOffset = region === 'head'
        ? initial.indexOf('hhhh')
        : region === 'mid'
          ? Math.floor((size - 4096) / 2) + 64
          : initial.lastIndexOf('tttt');
      await fh.write(Buffer.from('XXXX'), 0, 4, targetOffset);
    } finally {
      await fh.close();
    }
    await fs.appendFile(f.file, encode([user]));
    const afterMutation = await f.run();
    assert.equal(afterMutation.changed, false);
    assert.equal(afterMutation.scanMode, 'full', `expected full scan fallback for ${region} in-place mutation`);
    assert.equal(afterMutation.eventsRead, 5);
  }

  // D. Truncation falls back to full scan.
  {
    const initial = encode([pad('line1'), pad('line2')]);
    const f = await fixture(t, initial);
    assert.equal((await f.run()).scanMode, 'full');
    const shorter = encode([pad('line1')]);
    await fs.writeFile(f.file, shorter);
    const res = await f.run();
    assert.equal(res.changed, false);
    assert.equal(res.scanMode, 'full');
    assert.equal(res.eventsRead, 1);
  }

  // E. Atomic replacement with a new inode falls back to full scan even with identical content.
  {
    const initial = encode([request('a'), completion('a')]);
    const f = await fixture(t, initial);
    assert.equal((await f.run()).scanMode, 'full');
    const replacement = `${f.file}.replace`;
    await fs.writeFile(replacement, initial);
    await fs.rename(replacement, f.file);
    const res = await f.run();
    assert.equal(res.changed, false);
    assert.equal(res.scanMode, 'full');
    assert.equal(res.eventsRead, 2);
  }
});

test('verified-prefix cache evicts oldest entries once bounded capacity is exceeded', async (t) => {
  const root = await fs.mkdtemp(join(tmpdir(), 'twin-repair-lru-'));
  t.after(() => fs.rm(root, { recursive: true, force: true }));
  const log = logger().log;
  const content = encode([request('a'), completion('a')]);
  const total = MAX_VERIFIED_PREFIX_CACHE_ENTRIES + 2;

  for (let i = 0; i < total; i++) {
    const sid = `lru-session-${i}`;
    const dir = sessionDirFor(sid, root);
    await fs.mkdir(dir, { recursive: true });
    await fs.writeFile(join(dir, 'events.jsonl'), content);
    const res = await repairSessionTranscript(sid, log, root);
    assert.equal(res.scanMode, 'full');
  }

  // Oldest session was evicted -> must run a full scan again.
  const evicted = await repairSessionTranscript('lru-session-0', log, root);
  assert.equal(evicted.scanMode, 'full');

  // Most recent session is still retained -> hits cached fast path.
  const retained = await repairSessionTranscript(`lru-session-${total - 1}`, log, root);
  assert.equal(retained.scanMode, 'cached');
});

test('AbortSignal immediately aborts pre-aborted and in-flight scans and releases activeRepairs', async (t) => {
  const raw = encode([request('a'), completion('a'), user]);
  const f = await fixture(t, raw);

  // 1. Already-aborted signal returns skipped: 'aborted' without touching activeRepairs.
  const preAborted = new AbortController();
  preAborted.abort();
  const resPre = await f.run(logger().log, { signal: preAborted.signal });
  assert.equal(resPre.changed, false);
  assert.equal(resPre.skipped, 'aborted');

  // 2. Mid-stream abort destroys the stream immediately and releases activeRepairs.
  let activeStream = null;
  let streamStartedResolve;
  const streamStarted = new Promise((resolve) => { streamStartedResolve = resolve; });
  const originalOpen = fs.open.bind(fs);
  const openMock = t.mock.method(fs, 'open', async (...args) => {
    const handle = await originalOpen(...args);
    if (String(args[0]) === f.file && args[1] === 'r') {
      handle.createReadStream = () => {
        let pushed = false;
        activeStream = new Readable({
          read() {
            if (!pushed) {
              pushed = true;
              this.push(Buffer.from(encode([request('a')])));
              streamStartedResolve();
            }
          },
        });
        return activeStream;
      };
    }
    return handle;
  });

  const controller = new AbortController();
  const inflight = f.run(logger().log, { signal: controller.signal });
  await streamStarted;
  // While still in flight, a concurrent call sees activeRepairs ('in-use').
  assert.equal((await f.run()).skipped, 'in-use');

  controller.abort();
  const aborted = await inflight;
  assert.equal(aborted.changed, false);
  assert.equal(aborted.skipped, 'aborted');
  assert.equal(activeStream.destroyed, true);

  // After abort settles, activeRepairs is released and a fresh scan succeeds cleanly.
  openMock.mock.restore();
  const afterAbort = await f.run();
  assert.equal(afterAbort.changed, false);
  assert.equal(afterAbort.skipped, undefined);
  assert.equal(afterAbort.eventsRead, 3);
  assert.equal(await fs.readFile(f.file, 'utf8'), raw);
  assert.deepEqual(await fs.readdir(f.dir), ['events.jsonl']);

  // 3. Abort during pass-2 rewrite cleans up temp/backup files, preserves original, and releases activeRepairs.
  const orphanRaw = encode([request('orphan'), user]);
  const f2 = await fixture(t, orphanRaw);
  const rewriteController = new AbortController();
  const originalOpen2 = fs.open.bind(fs);
  const rewriteMock = t.mock.method(fs, 'open', async (...args) => {
    const handle = await originalOpen2(...args);
    if (String(args[0]).includes('.repair-tmp.')) {
      handle.createWriteStream = () => new Writable({
        write(_chunk, _encoding, callback) {
          rewriteController.abort();
          callback();
        },
      });
    }
    return handle;
  });
  const abortedRewrite = await f2.run(logger().log, { signal: rewriteController.signal });
  assert.equal(abortedRewrite.changed, false);
  assert.equal(abortedRewrite.skipped, 'aborted');
  assert.equal(await fs.readFile(f2.file, 'utf8'), orphanRaw);
  assert.deepEqual(await fs.readdir(f2.dir), ['events.jsonl']);
  rewriteMock.mock.restore();
  const recovered = await f2.run();
  assert.equal(recovered.changed, true);
  assert.equal(recovered.repairs.length, 1);
});

test('ConversationWorker aborts transcript preparation and releases activeRepairs when 60s init deadline fires', async (t) => {
  const f = await fixture(t, encode([request('a'), completion('a')]));
  let now = 1_700_000_000_000;
  let scheduledDeadline = null;
  const timeouts = [];
  let activeStream = null;
  let streamEnteredResolve;
  const streamEntered = new Promise((resolve) => { streamEnteredResolve = resolve; });

  const originalOpen = fs.open.bind(fs);
  const openMock = t.mock.method(fs, 'open', async (...args) => {
    const handle = await originalOpen(...args);
    if (String(args[0]) === f.file && args[1] === 'r') {
      handle.createReadStream = () => {
        activeStream = new Readable({
          read() { streamEnteredResolve(); },
        });
        return activeStream;
      };
    }
    return handle;
  });

  const worker = new ConversationWorker({
    conversationId: 'conv-transcript-timeout',
    resumeSessionId: sessionId,
    configDir: f.root,
    systemPrompt: 'test',
    clock: () => now,
    setTimer: (fn, delayMs) => {
      if (delayMs === 60_000) scheduledDeadline = fn;
      return { delayMs };
    },
    clearTimer: () => {},
    clientFactory: async () => ({
      createSession: () => new Promise(() => {}),
      resumeSession: () => new Promise(() => {}),
      listModels: async () => [],
    }),
    onSessionId: () => {},
    onReply: async () => {},
    onSessionInitTimeout: (info) => timeouts.push(info),
    log: () => {},
  });

  const warmPromise = worker.warmUp().catch((err) => err);
  await streamEntered;
  assert.equal(typeof scheduledDeadline, 'function');
  assert.equal(activeStream.destroyed, false);

  now += 60_003;
  scheduledDeadline();

  const initErr = await warmPromise;
  assert.equal(initErr.code, SESSION_INIT_TIMEOUT_CODE);
  assert.match(initErr.message, /Stage: transcript preparation/);
  assert.equal(timeouts.length, 1);
  assert.equal(timeouts[0].stage, 'transcript preparation');
  assert.equal(activeStream.destroyed, true, 'deadline timer must synchronously destroy the transcript read stream');

  // Wait deterministically for the aborted transcript preparation and worker initialization
  // cleanup to settle (including libuv fh.close() and activeRepairs release in finally).
  openMock.mock.restore();
  await worker.shutdownAndWait().catch((err) => {
    assert.match(err.message, /initialization timed out/);
  });
  const followUp = await f.run();
  assert.equal(followUp.changed, false);
  assert.equal(followUp.skipped, undefined, 'activeRepairs lock must be released after deadline abort');
  assert.equal(followUp.eventsRead, 2);
});

test('bounded backup retention keeps only the newest N valid backups across repeated repairs and pins the fresh backup', async (t) => {
  assert.equal(DEFAULT_MAX_TRANSCRIPT_BACKUPS, 2);
  const f = await fixture(t, encode([request('r1')]));
  const baseMs = 1_700_000_000_000;
  // Seed older backups, including a 0-byte stale file and a backup with a future mtime to verify pinning.
  const oldest = join(f.dir, `events.jsonl.bak.${baseMs}.old-1`);
  const middle = join(f.dir, `events.jsonl.bak.${baseMs + 1000}.old-2`);
  const futureMtime = join(f.dir, `events.jsonl.bak.${baseMs + 2000}.old-3`);
  const emptyStale = join(f.dir, `events.jsonl.bak.${baseMs + 3000}.empty`);
  await fs.writeFile(oldest, 'older-1\n');
  await fs.writeFile(middle, 'older-2\n');
  await fs.writeFile(futureMtime, 'older-3\n');
  await fs.writeFile(emptyStale, '');
  await fs.utimes(oldest, new Date(baseMs), new Date(baseMs));
  await fs.utimes(middle, new Date(baseMs + 1000), new Date(baseMs + 1000));
  await fs.utimes(futureMtime, new Date(Date.now() + 3_600_000), new Date(Date.now() + 3_600_000));

  const result = await repairSessionTranscript(sessionId, logger().log, f.root, { maxBackups: 2 });
  assert.equal(result.changed, true);
  assert.equal(result.prunedBackups, 3);
  const remaining = (await fs.readdir(f.dir)).filter((name) => name.startsWith('events.jsonl.bak.'));
  assert.equal(remaining.length, 2);
  assert.ok(remaining.includes(result.backupPath.split(/[\\/]/).pop()), 'freshly written backup must always be retained');
  assert.ok(remaining.includes(`events.jsonl.bak.${baseMs + 2000}.old-3`));
  assert.equal(await fs.readFile(f.file, 'utf8').then((s) => s.includes('_twinRecover')), true);
});

test('healthy scan prunes accumulated legacy .bak.* files while leaving events.jsonl and non-backup entries untouched', async (t) => {
  const healthyRaw = encode([request('ok'), completion('ok')]);
  const f = await fixture(t, healthyRaw);
  const baseMs = 1_700_000_000_000;
  for (let i = 0; i < 6; i++) {
    const p = join(f.dir, `events.jsonl.bak.${baseMs + i * 1000}.id-${i}`);
    await fs.writeFile(p, `backup-${i}\n`);
    await fs.utimes(p, new Date(baseMs + i * 1000), new Date(baseMs + i * 1000));
  }
  // Unrelated file and a directory sharing the prefix must never be deleted.
  await fs.writeFile(join(f.dir, 'workspace.yaml'), 'id: test\n');
  await fs.mkdir(join(f.dir, 'events.jsonl.bak.dir'));

  const result = await repairSessionTranscript(sessionId, logger().log, f.root);
  assert.equal(result.changed, false);
  assert.equal(result.skipped, undefined);
  assert.equal(result.prunedBackups, 4);
  assert.equal(await fs.readFile(f.file, 'utf8'), healthyRaw);
  const entries = await fs.readdir(f.dir);
  const baks = entries.filter((name) => name.startsWith('events.jsonl.bak.') && name !== 'events.jsonl.bak.dir').sort();
  assert.deepEqual(baks, [
    `events.jsonl.bak.${baseMs + 4000}.id-4`,
    `events.jsonl.bak.${baseMs + 5000}.id-5`,
  ]);
  assert.ok(entries.includes('workspace.yaml'));
  assert.ok(entries.includes('events.jsonl.bak.dir'));
});

test('backup pruning failures log a warning without blocking repair or corrupting events.jsonl', async (t) => {
  const raw = encode([request('a')]);
  const f = await fixture(t, raw);
  const baseMs = 1_700_000_000_000;
  const locked = join(f.dir, `events.jsonl.bak.${baseMs}.locked`);
  const removable = join(f.dir, `events.jsonl.bak.${baseMs + 1000}.removable`);
  const newest = join(f.dir, `events.jsonl.bak.${baseMs + 2000}.newest`);
  for (const [idx, p] of [locked, removable, newest].entries()) {
    await fs.writeFile(p, `bak-${idx}\n`);
    await fs.utimes(p, new Date(baseMs + idx * 1000), new Date(baseMs + idx * 1000));
  }
  const originalRm = fs.rm.bind(fs);
  t.mock.method(fs, 'rm', async (target, opts) => {
    if (String(target).endsWith('.locked')) throw Object.assign(new Error('synthetic EBUSY'), { code: 'EBUSY' });
    return originalRm(target, opts);
  });
  const { log, entries } = logger();
  const result = await repairSessionTranscript(sessionId, log, f.root, { maxBackups: 2 });
  assert.equal(result.changed, true);
  assert.equal(result.skipped, undefined);
  assert.equal(result.prunedBackups, 1, 'remaining stale backup should still be pruned despite one EBUSY failure');
  assert.ok(entries.some((entry) => entry.message.includes('failed to prune stale transcript backup')));
  const after = await fs.readFile(f.file, 'utf8');
  assert.ok(after.includes('"_twinRecover":true'));
  const dirEntries = await fs.readdir(f.dir);
  assert.ok(dirEntries.includes(`events.jsonl.bak.${baseMs}.locked`));
  assert.ok(!dirEntries.includes(`events.jsonl.bak.${baseMs + 1000}.removable`));
});

test('large transcript warning fires at or above the configured threshold and records fileSizeBytes', async (t) => {
  assert.equal(LARGE_TRANSCRIPT_WARN_BYTES, 256 * 1024 * 1024);
  const raw = encode([request('a'), completion('a')]);
  const f = await fixture(t, raw);
  const size = Buffer.byteLength(raw);

  const below = logger();
  const r1 = await repairSessionTranscript(sessionId, below.log, f.root, { largeTranscriptWarnBytes: size + 1 });
  assert.equal(r1.fileSizeBytes, size);
  assert.equal(below.entries.some((e) => e.message.includes('large session transcript detected')), false);

  const above = logger();
  const r2 = await repairSessionTranscript(sessionId, above.log, f.root, { largeTranscriptWarnBytes: size });
  assert.equal(r2.fileSizeBytes, size);
  const warn = above.entries.find((e) => e.message.includes('large session transcript detected'));
  assert.ok(warn, 'expected structured warning when transcript size meets threshold');
  assert.equal(warn.context.sizeBytes, size);
});

test('cached and incremental scan paths prune excess backups and warn on large transcripts', async (t) => {
  const initial = encode([request('a'), completion('a')]);
  const f = await fixture(t, initial);
  const first = await repairSessionTranscript(sessionId, logger().log, f.root);
  assert.equal(first.scanMode, 'full');

  const baseMs = 1_700_000_000_000;
  for (let i = 0; i < 4; i++) {
    const p = join(f.dir, `events.jsonl.bak.${baseMs + i * 1000}.c-${i}`);
    await fs.writeFile(p, `bak-${i}\n`);
    await fs.utimes(p, new Date(baseMs + i * 1000), new Date(baseMs + i * 1000));
  }
  const cachedLog = logger();
  const cached = await repairSessionTranscript(sessionId, cachedLog.log, f.root, {
    maxBackups: 2,
    largeTranscriptWarnBytes: Buffer.byteLength(initial),
  });
  assert.equal(cached.scanMode, 'cached');
  assert.equal(cached.prunedBackups, 2);
  assert.equal(cached.fileSizeBytes, Buffer.byteLength(initial));
  assert.ok(cachedLog.entries.some((e) => e.message.includes('large session transcript detected')));

  await fs.appendFile(f.file, encode([user]));
  const extraBak = join(f.dir, `events.jsonl.bak.${baseMs + 5000}.inc`);
  await fs.writeFile(extraBak, 'bak-inc\n');
  const incLog = logger();
  const inc = await repairSessionTranscript(sessionId, incLog.log, f.root, {
    maxBackups: 2,
    largeTranscriptWarnBytes: Buffer.byteLength(initial),
  });
  assert.equal(inc.scanMode, 'incremental');
  assert.equal(inc.prunedBackups, 1);
  assert.ok(incLog.entries.some((e) => e.message.includes('large session transcript detected')));
  assert.equal((await fs.readdir(f.dir)).filter((n) => n.startsWith('events.jsonl.bak.')).length, 2);
});
