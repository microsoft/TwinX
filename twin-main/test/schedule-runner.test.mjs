// Copyright (c) Microsoft Corporation.
// Licensed under the MIT License.

import assert from 'node:assert/strict';
import childProcess from 'node:child_process';
import { EventEmitter } from 'node:events';
import { mkdtempSync, rmSync, writeFileSync } from 'node:fs';
import { syncBuiltinESMExports } from 'node:module';
import { tmpdir } from 'node:os';
import { join } from 'node:path';
import { PassThrough } from 'node:stream';
import { setImmediate as nextTurn } from 'node:timers/promises';
import { test } from 'node:test';
import { openDb, migrate } from '../dist/db.js';
import { SchedulesRepo } from '../dist/schedule/repo.js';
import { runScript } from '../dist/schedule/runner.js';
import { ScheduleScanner } from '../dist/schedule/scanner.js';

const scriptSchedule = { script: 'fixture', scriptRunner: 'local', scriptTimeoutMs: 30_000 };

function mockChild(t) {
  const child = new EventEmitter();
  child.stdout = new PassThrough();
  child.stderr = new PassThrough();
  child.kill = t.mock.fn(() => true);
  t.mock.method(childProcess, 'spawn', () => child);
  syncBuiltinESMExports();
  t.after(() => {
    child.stdout.destroy();
    child.stderr.destroy();
    t.mock.restoreAll();
    syncBuiltinESMExports();
  });
  return child;
}

for (const exitCode of [0, 7]) {
  test(`runner drains trailing stdout/stderr after exit (${exitCode})`, async t => {
    const child = mockChild(t);
    let settled = false;
    const pending = runScript(scriptSchedule).then(result => { settled = true; return result; });
    child.emit('exit', exitCode);
    await nextTurn();
    const settledAtExit = settled;
    child.stdout.write(' {"result":"complete"}\n');
    child.stderr.write(' trailing diagnostic\n');
    child.stdout.end();
    child.stderr.end();
    child.emit('close', exitCode);
    const result = await pending;
    assert.equal(settledAtExit, false, 'exit is not the stdio-drained boundary');
    assert.equal(result.stdout, '{"result":"complete"}');
    assert.equal(result.stderr, 'trailing diagnostic');
    assert.equal(result.exitCode, exitCode);
    assert.equal(result.timedOut, false);
    assert.equal(result.error, undefined);
  });
}

test('runner preserves spawn errors when close follows error', async t => {
  const child = mockChild(t);
  t.mock.timers.enable({ apis: ['setTimeout'] });
  const pending = runScript(scriptSchedule);
  child.emit('error', new Error('spawn fixture ENOENT'));
  const result = await pending;
  child.emit('close', -2);
  t.mock.timers.tick(31_000);
  assert.equal(await pending, result);
  assert.equal(result.exitCode, null);
  assert.equal(result.error, 'spawn fixture ENOENT');
  assert.equal(result.timedOut, false);
  assert.equal(child.kill.mock.callCount(), 0);
});

test('runner timeout retains trailing output and its failure result through close', async t => {
  const child = mockChild(t);
  t.mock.timers.enable({ apis: ['setTimeout'] });
  let settled = false;
  const pending = runScript({ ...scriptSchedule, scriptTimeoutMs: 100 })
    .then(result => { settled = true; return result; });
  t.mock.timers.tick(100);
  child.emit('exit', null, 'SIGTERM');
  await nextTurn();
  const settledAtExit = settled;
  child.stdout.write('partial output\n');
  child.stderr.write('shutdown diagnostic\n');
  child.emit('close', null, 'SIGTERM');
  const result = await pending;
  t.mock.timers.tick(1000);
  assert.equal(settledAtExit, false);
  assert.deepEqual(child.kill.mock.calls.map(call => call.arguments), [['SIGTERM']]);
  assert.equal(result.stdout, 'partial output');
  assert.equal(result.stderr, 'shutdown diagnostic');
  assert.equal(result.exitCode, null);
  assert.equal(result.timedOut, true);
  assert.equal(result.error, 'timed out');
});

test('timeout settles once and releases inherited pipes even without close', async t => {
  const child = mockChild(t);
  t.mock.timers.enable({ apis: ['setTimeout'] });
  const pending = runScript({ ...scriptSchedule, scriptTimeoutMs: 100 });
  child.emit('exit', 0);
  child.stdout.write('captured before deadline');
  t.mock.timers.tick(100);
  t.mock.timers.tick(1000);
  const result = await pending;
  assert.equal(result.timedOut, true);
  assert.equal(result.error, 'timed out');
  assert.equal(result.exitCode, 0);
  assert.equal(result.stdout, 'captured before deadline');
  assert.equal(child.stdout.destroyed, true);
  assert.equal(child.stderr.destroyed, true);
  assert.deepEqual(child.kill.mock.calls.map(call => call.arguments), [['SIGTERM'], ['SIGKILL']]);
  child.emit('close', 0);
  child.emit('error', new Error('late error'));
  assert.equal(await pending, result);
});

test('real spawn failure and timed-out shell return failure results', { timeout: 10_000 }, async () => {
  const missing = await runScript({
    ...scriptSchedule,
    scriptShell: 'twin-schedule-nonexistent-shell-fe2ba420',
  });
  assert.equal(missing.exitCode, null);
  assert.match(missing.error, /ENOENT/);
  assert.equal(missing.timedOut, false);
  const timedOut = await runScript({
    ...scriptSchedule,
    scriptShell: process.platform === 'win32' ? 'pwsh' : 'sh',
    script: process.platform === 'win32' ? 'Start-Sleep -Seconds 30' : 'exec sleep 30',
    scriptTimeoutMs: 100,
  });
  assert.equal(timedOut.timedOut, true);
  assert.equal(timedOut.error, 'timed out');
});

test('scanner persists and dispatches real shell output while preserving script gates', async t => {
  const db = openDb(':memory:');
  t.after(() => db.close());
  migrate(db);
  const schedules = new SchedulesRepo(db);
  const dispatched = [];
  const scanner = new ScheduleScanner({
    schedules,
    conversations: {
      get: id => ({ id, kind: 'personal', serviceUrl: 'https://example.test', tenantId: 'fixture' }),
    },
    orchestrator: { handle: async event => { dispatched.push(event); } },
    log: () => {},
  });
  const windows = process.platform === 'win32';
  const payload = JSON.stringify({ result: 'x'.repeat(16_384), tail: 'last-byte' });
  const outputScript = windows
    ? `[Console]::Out.Write('${payload}'); [Console]::Error.Write('diagnostic'); exit 0`
    : `printf '%s' '${payload}'; printf diagnostic >&2; exit 0`;
  const base = {
    conversationId: 'schedule-runner-fixture',
    cron: '0 * * * *',
    prompt: '{{output}}|{{stderr}}|{{exit_code}}',
    scriptShell: windows ? 'pwsh' : 'sh',
  };
  const row = schedules.insert({ ...base, script: outputScript });
  const fired = await scanner.fireNow(row.id);
  assert.equal(fired.status, 'fired');
  assert.equal(fired.result.stdout, payload);
  assert.equal(fired.result.stderr, 'diagnostic');
  assert.equal(fired.result.exitCode, 0);
  assert.equal(schedules.get(row.id).lastOutput, payload.slice(0, 4096));
  assert.equal(schedules.get(row.id).lastError, null);
  assert.equal(dispatched[0].text, `${payload}|diagnostic|0`);

  const failed = schedules.insert({
    ...base,
    script: windows ? "[Console]::Error.Write('failure'); exit 7" : 'printf failure >&2; exit 7',
  });
  assert.equal((await scanner.fireNow(failed.id)).status, 'skipped_failed');
  assert.equal(schedules.get(failed.id).lastError, 'failure');
  const empty = schedules.insert({ ...base, script: 'exit 0' });
  assert.equal((await scanner.fireNow(empty.id)).status, 'skipped_no_output');
  assert.equal(dispatched.length, 1);
  const pure = schedules.insert({ ...base, prompt: 'no script' });
  assert.equal((await scanner.fireNow(pure.id)).status, 'fired');
  assert.equal(dispatched[1].text, 'no script');
});

for (const shellExits of [false, true]) {
  test(`inherited descendant pipes cannot block subsequent schedules (shell exits: ${shellExits})`,
    { timeout: 20_000 }, async t => {
      const dir = mkdtempSync(join(tmpdir(), 'twin-schedule-drain-'));
      const fixture = join(dir, 'hold-pipes.cjs');
      writeFileSync(fixture, 'console.log(process.pid); setTimeout(() => {}, 15000);\n');
      const db = openDb(':memory:');
      migrate(db);
      const schedules = new SchedulesRepo(db);
      const dispatched = [];
      const scanner = new ScheduleScanner({
        schedules,
        conversations: {
          get: id => ({ id, kind: 'personal', serviceUrl: 'https://example.test', tenantId: 'fixture' }),
        },
        orchestrator: { handle: async event => { dispatched.push(event); } },
        log: () => {},
      });
      const windows = process.platform === 'win32';
      const script = windows
        ? (shellExits
          ? `Start-Process -FilePath '${process.execPath}' -ArgumentList '"${fixture}"' -NoNewWindow; exit 0`
          : `& '${process.execPath}' '${fixture}'`)
        : `'${process.execPath}' '${fixture}'${shellExits ? ' & exit 0' : ''}`;
      const base = {
        conversationId: 'schedule-pipe-fixture',
        cron: '0 * * * *',
        prompt: 'fixture',
        nextFireAt: Date.now() - 1000,
      };
      const held = schedules.insert({
        ...base, script, scriptShell: windows ? 'pwsh' : 'sh', scriptTimeoutMs: 3500,
      });
      const next = schedules.insert({ ...base, prompt: 'next schedule' });
      const fire = t.mock.method(scanner, 'fireSchedule');
      t.after(() => {
        const pid = Number(schedules.get(held.id).lastOutput?.trim());
        if (Number.isInteger(pid) && pid > 0) {
          try { process.kill(pid); } catch (error) {
            if (error.code !== 'ESRCH') throw error;
          }
        }
        db.close();
        rmSync(dir, { recursive: true, force: true });
      });
      const started = Date.now();
      await scanner.tick();
      const elapsed = Date.now() - started;
      assert.ok(elapsed < 10_000, `descendant-held pipes delayed the scanner for ${elapsed}ms`);
      assert.equal((await fire.mock.calls[0].result).result.timedOut, true);
      assert.equal(schedules.get(held.id).lastStatus, 'skipped_failed');
      assert.equal(schedules.get(held.id).lastError, 'timed out');
      assert.match(schedules.get(held.id).lastOutput, /^\d+$/);
      assert.equal(schedules.get(next.id).lastStatus, 'fired');
      assert.deepEqual(dispatched.map(event => event.text), ['next schedule']);
      assert.equal(scanner.isBusy(), false);
    });
}
