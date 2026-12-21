// Copyright (c) Microsoft Corporation.
// Licensed under the MIT License.

import assert from 'node:assert/strict';
import test from 'node:test';
import { spawn } from 'node:child_process';
import { once } from 'node:events';
import { mkdtempSync, rmSync } from 'node:fs';
import { tmpdir } from 'node:os';
import { join } from 'node:path';

const loggerUrl = new URL('../dist/log.js', import.meta.url).href;

async function run(t, source) {
  const dir = mkdtempSync(join(tmpdir(), 'twin-logger-'));
  t.after(() => rmSync(dir, { recursive: true, force: true }));
  const child = spawn(process.execPath, ['--input-type=module', '-e', `
    import assert from 'node:assert/strict';
    import * as fs from 'node:fs';
    import { join } from 'node:path';
    import { configureLogDir, createProcessErrorHandler, flushLogs, flushLogsSync, getLogger, log, LOG_LIMITS } from ${JSON.stringify(loggerUrl)};
    const dir = process.argv[1];
    const logger = getLogger('test', { bot: 'fixture' });
    const todayStamp = () => new Date().toISOString().slice(0, 10).replaceAll('-', '');
    const todayName = () => 'twin-' + todayStamp() + '.jsonl';
    const loggerFiles = () => fs.readdirSync(dir).filter(name => /^twin-\\d{8}(?:-\\d+)?\\.jsonl$/.test(name)).sort();
    const rows = name => fs.readFileSync(join(dir, name), 'utf8').trim().split('\\n').filter(Boolean).map(line => JSON.parse(line));
    ${source}
  `, dir], {
    env: { ...process.env, TWIN_LOG_DEBUG: '0' },
    stdio: ['ignore', 'ignore', 'pipe'],
  });
  let stderr = '';
  child.stderr.on('data', bytes => { stderr = (stderr + bytes).slice(-4096); });
  const timeout = setTimeout(() => child.kill(), 30_000);
  try {
    const [code] = await once(child, 'exit');
    assert.equal(code, 0, stderr);
    return { dir, stderr };
  } finally {
    clearTimeout(timeout);
    if (child.exitCode === null && child.signalCode === null) child.kill();
  }
}

test('shared and legacy logger APIs retain twin-YYYYMMDD.jsonl, fields, repeated errors and debug gate', t => run(t, `
  configureLogDir(dir);
  logger.debug('hidden');
  logger.info('normal', { n: 1 });
  logger.child({ child: true }).warn('warning');
  logger.error('repeat');
  logger.error('repeat');
  log.info('legacy');
  await flushLogs();
  assert.deepEqual(loggerFiles(), [todayName()]);
  const records = rows(todayName());
  assert.equal(records.length, 5);
  assert.equal(records[0].component, 'test');
  assert.equal(records[0].bot, 'fixture');
  assert.equal(records[0].n, 1);
  assert.equal(records[1].child, true);
  assert.equal(records.filter(row => row.msg === 'repeat').length, 2);
  assert.equal(records.at(-1).component, 'app');
  assert.ok(records.every(row => !Number.isNaN(Date.parse(row.ts))));
`));

test('sustained burst rotates and stays within file, archive count and byte limits', t => run(t, `
  configureLogDir(dir);
  for (let i = 0; i < 4500; i++) {
    logger.info('rolling', { i, text: 'x'.repeat(16 * 1024) });
    // Yield periodically so async batches drain without hitting the 4 MiB in-memory cap.
    if (i % 128 === 127) await flushLogs();
  }
  await flushLogs();
  const names = loggerFiles();
  const active = todayName();
  assert.ok(names.includes(active), 'active daily log must exist');
  assert.ok(names.length <= LOG_LIMITS.archiveFiles + 1, 'too many files: ' + names.length);
  let archiveBytes = 0;
  const records = [];
  for (const name of names) {
    const bytes = fs.statSync(join(dir, name)).size;
    assert.ok(bytes <= LOG_LIMITS.fileBytes, name + ' exceeded fileBytes: ' + bytes);
    if (name !== active) archiveBytes += bytes;
    if (bytes) {
      assert.ok(fs.readFileSync(join(dir, name), 'utf8').endsWith('\\n'));
      records.push(...rows(name));
    }
  }
  assert.ok(archiveBytes <= LOG_LIMITS.archiveBytes, 'archiveBytes exceeded: ' + archiveBytes);
  const totalBytes = archiveBytes + fs.statSync(join(dir, active)).size;
  assert.ok(totalBytes <= LOG_LIMITS.archiveBytes + LOG_LIMITS.fileBytes, 'totalBytes exceeded: ' + totalBytes);
  assert.ok(records.some(row => row.i === 4499), 'newest record must be preserved');
  assert.ok(!records.some(row => row.i === 0), 'oldest record must have been pruned');
`));

test('startup prunes excess legacy daily logs by count and bytes without touching unrelated files', t => run(t, `
  for (let i = 1; i <= 9; i++) {
    const path = join(dir, 'twin-2026010' + i + '.jsonl');
    fs.writeFileSync(path, '{"legacy":' + i + '}\\n');
    fs.utimesSync(path, new Date(i * 1000), new Date(i * 1000));
  }
  for (const name of ['keep-warm.log', 'events.jsonl', 'twin-events.jsonl', 'user-owned.txt']) {
    fs.writeFileSync(join(dir, name), 'do not touch');
  }
  configureLogDir(dir);
  assert.equal(fs.existsSync(join(dir, 'twin-20260101.jsonl')), false);
  assert.equal(fs.existsSync(join(dir, 'twin-20260102.jsonl')), false);
  assert.equal(fs.existsSync(join(dir, 'twin-20260109.jsonl')), true);
  logger.info('new');
  await flushLogs();
  for (const name of ['keep-warm.log', 'events.jsonl', 'twin-events.jsonl', 'user-owned.txt']) {
    assert.equal(fs.readFileSync(join(dir, name), 'utf8'), 'do not touch');
  }
  assert.equal(rows(todayName()).at(-1).msg, 'new');
`));

test('startup enforces archive byte budget across legacy logs while ignoring large unrelated logs', t => run(t, `
  for (let i = 1; i <= 3; i++) {
    const path = join(dir, 'twin-2026010' + i + '.jsonl');
    fs.writeFileSync(path, '');
    fs.truncateSync(path, 20 * 1024 * 1024);
    fs.utimesSync(path, new Date(i * 1000), new Date(i * 1000));
  }
  const other = join(dir, 'keep-warm.log');
  fs.writeFileSync(other, '');
  fs.truncateSync(other, 100 * 1024 * 1024);
  configureLogDir(dir);
  logger.info('new');
  await flushLogs();
  assert.equal(fs.existsSync(join(dir, 'twin-20260101.jsonl')), false);
  assert.equal(fs.existsSync(join(dir, 'twin-20260102.jsonl')), true);
  assert.equal(fs.existsSync(join(dir, 'twin-20260103.jsonl')), true);
  const total = loggerFiles().reduce((sum, name) => sum + fs.statSync(join(dir, name)).size, 0);
  assert.ok(total <= LOG_LIMITS.archiveBytes + LOG_LIMITS.fileBytes);
  assert.equal(fs.statSync(other).size, 100 * 1024 * 1024);
`));

test('startup reclaims a pre-existing 100 MiB active file and preserves a 10 MiB active file as archive', t => run(t, `
  const hugeDir = join(dir, 'huge');
  fs.mkdirSync(hugeDir, { recursive: true });
  const active = todayName();
  fs.writeFileSync(join(hugeDir, active), '');
  fs.truncateSync(join(hugeDir, active), 100 * 1024 * 1024);
  configureLogDir(hugeDir);
  logger.info('after-huge-restart');
  await flushLogs();
  assert.deepEqual(fs.readdirSync(hugeDir), [active]);
  assert.ok(fs.statSync(join(hugeDir, active)).size < LOG_LIMITS.fileBytes);
  assert.equal(JSON.parse(fs.readFileSync(join(hugeDir, active), 'utf8').trim()).msg, 'after-huge-restart');

  const mediumDir = join(dir, 'medium');
  fs.mkdirSync(mediumDir, { recursive: true });
  fs.writeFileSync(join(mediumDir, active), '');
  fs.truncateSync(join(mediumDir, active), 10 * 1024 * 1024);
  configureLogDir(mediumDir);
  logger.info('after-medium-restart');
  await flushLogs();
  const mediumFiles = fs.readdirSync(mediumDir).sort();
  assert.equal(mediumFiles.length, 2);
  assert.ok(mediumFiles.includes(active));
  assert.ok(mediumFiles.includes('twin-' + todayStamp() + '-1.jsonl'));
  assert.equal(fs.statSync(join(mediumDir, 'twin-' + todayStamp() + '-1.jsonl')).size, 10 * 1024 * 1024);
  assert.equal(JSON.parse(fs.readFileSync(join(mediumDir, active), 'utf8').trim()).msg, 'after-medium-restart');
`));

test('UTC midnight rollover starts a new daily file and enrolls yesterday into retention', t => run(t, `
  const RealDate = Date;
  let now = RealDate.parse('2026-11-06T23:59:59.950Z');
  globalThis.Date = class extends RealDate {
    constructor(...args) { super(...(args.length ? args : [now])); }
    static now() { return now; }
  };
  for (let i = 1; i <= 7; i++) {
    const path = join(dir, 'twin-2026100' + i + '.jsonl');
    fs.writeFileSync(path, '{"old":' + i + '}\\n');
    fs.utimesSync(path, new RealDate(i * 1000), new RealDate(i * 1000));
  }
  configureLogDir(dir);
  logger.info('before midnight');
  now = RealDate.parse('2026-11-07T00:00:00.001Z');
  logger.info('after midnight');
  await flushLogs();
  assert.equal(fs.existsSync(join(dir, 'twin-20261001.jsonl')), false, 'oldest archive should prune at rollover');
  assert.equal(rows('twin-20261106.jsonl').at(-1).msg, 'before midnight');
  assert.equal(rows('twin-20261107.jsonl').at(-1).msg, 'after midnight');
  assert.equal(loggerFiles().length, LOG_LIMITS.archiveFiles + 1);
`));

test('oversized records (including multi-byte emoji) are truncated to valid bounded JSONL', t => run(t, `
  configureLogDir(dir);
  logger.info('large', { text: '🙂'.repeat(500_000) });
  logger.info('normal-after');
  await flushLogs();
  const records = rows(todayName());
  assert.equal(records.length, 2);
  assert.equal(records[0].msg, 'Oversized log record truncated');
  assert.ok(records[0].originalBytes > LOG_LIMITS.recordBytes);
  assert.ok(records[0].preview.includes('"msg":"large"'));
  const lastCharCode = records[0].preview.charCodeAt(records[0].preview.length - 1);
  assert.ok(!(lastCharCode >= 0xd800 && lastCharCode <= 0xdbff), 'preview must not end with lone high surrogate');
  assert.equal(records[1].msg, 'normal-after');
  for (const row of records) {
    assert.ok(Buffer.byteLength(JSON.stringify(row) + '\\n', 'utf8') <= LOG_LIMITS.recordBytes);
  }
`));

test('switching log directories flushes pending writes, leaves no open handles, and allows immediate cleanup', t => run(t, `
  const firstDir = join(dir, 'first');
  const secondDir = join(dir, 'second');
  configureLogDir(firstDir);
  logger.info('first');
  configureLogDir(secondDir);
  logger.info('second');
  flushLogsSync();
  assert.equal(JSON.parse(fs.readFileSync(join(firstDir, todayName()), 'utf8').trim()).msg, 'first');
  assert.equal(JSON.parse(fs.readFileSync(join(secondDir, todayName()), 'utf8').trim()).msg, 'second');
  fs.rmSync(firstDir, { recursive: true, force: true });
  assert.equal(fs.existsSync(firstDir), false);
`));

test('buffered writes do not perform synchronous disk append on emit and flush asynchronously', t => run(t, `
  configureLogDir(dir);
  const target = join(dir, todayName());
  assert.equal(fs.existsSync(target), false);
  logger.info('buffered-1');
  logger.info('buffered-2');
  // Hot path must not block the event loop with appendFileSync.
  assert.equal(fs.existsSync(target), false, 'expected log write to be buffered asynchronously');
  await flushLogs();
  const records = rows(todayName());
  assert.deepEqual(records.map(r => r.msg), ['buffered-1', 'buffered-2']);
`));

test('cached file size avoids per-line statSync and recovers cleanly if active file disappears', t => run(t, `
  configureLogDir(dir);
  logger.info('first-line');
  await flushLogs();
  const target = join(dir, todayName());
  const firstSize = fs.statSync(target).size;
  assert.ok(firstSize > 0);
  // Write a batch that stays under fileBytes using cached size without re-statting per line.
  for (let i = 0; i < 50; i++) logger.info('batch-line', { i });
  await flushLogs();
  assert.equal(rows(todayName()).length, 51);
  // If the file is unlinked externally, subsequent writes recreate it without error.
  fs.unlinkSync(target);
  logger.info('recreated-after-unlink');
  await flushLogs();
  assert.equal(rows(todayName()).at(-1).msg, 'recreated-after-unlink');
`));

test('unyielded burst bounds pending memory, preserves newest records, and emits an overflow warning', t => run(t, `
  configureLogDir(dir);
  // Push > LOG_LIMITS.pendingBytes (4 MiB) synchronously without yielding to the event loop.
  for (let i = 0; i < 400; i++) {
    logger.info('burst', { i, pad: 'z'.repeat(16 * 1024) });
  }
  await flushLogs();
  const records = loggerFiles().flatMap(rows);
  const overflow = records.find(r => r.component === 'log' && r.msg === 'Log buffer overflow; oldest pending records dropped');
  assert.ok(overflow, 'expected observable overflow warning record');
  assert.ok(overflow.droppedRecords > 0);
  assert.ok(records.some(r => r.msg === 'burst' && r.i === 399), 'newest record must survive backpressure');
  assert.ok(!records.some(r => r.msg === 'burst' && r.i === 0), 'oldest record should be dropped first');
`));

test('process.exit and createProcessErrorHandler synchronously flush buffered crash/shutdown logs', async t => {
  const { dir } = await run(t, `
    configureLogDir(dir);
    logger.info('queued-before-fatal');
    createProcessErrorHandler(logger, 'uncaughtException')(new Error('boom-crash'));
    // Immediately readable synchronously after createProcessErrorHandler returns.
    const afterFatal = rows(todayName());
    assert.ok(afterFatal.some(r => r.msg === 'queued-before-fatal'));
    assert.ok(afterFatal.some(r => r.msg === 'uncaughtException' && r.message === 'boom-crash'));
    // Now queue one more line and exit immediately without calling flushLogs().
    logger.info('final-before-exit');
    process.exit(0);
  `);
  const today = 'twin-' + new Date().toISOString().slice(0, 10).replaceAll('-', '') + '.jsonl';
  const fs = await import('node:fs');
  const finalRows = fs.readFileSync(join(dir, today), 'utf8').trim().split('\n').filter(Boolean).map(l => JSON.parse(l));
  assert.ok(finalRows.some(r => r.msg === 'final-before-exit'), 'exit handler must flush buffered logs synchronously');
});

test('write failures never throw and throttle repeated stderr warnings', async t => {
  const { stderr } = await run(t, `
    const blocker = join(dir, 'not-a-dir');
    fs.writeFileSync(blocker, 'file');
    configureLogDir(blocker);
    for (let i = 0; i < 20; i++) logger.info('failing-' + i);
  `);
  const matches = stderr.match(/\[log\] write failed:/g) ?? [];
  assert.equal(matches.length, 1, 'expected throttled single write-failed message, got: ' + stderr);
});
