import test from 'node:test';
import assert from 'node:assert/strict';
import { closeSync, linkSync, mkdtempSync, mkdirSync, openSync, readdirSync, symlinkSync, writeFileSync, rmSync } from 'node:fs';
import { randomUUID } from 'node:crypto';
import { tmpdir } from 'node:os';
import { join } from 'node:path';
import { spawn } from 'node:child_process';
import { listInuseLocks, reclaimDeadSdkLocks, summarizeLocks } from '../dist/agent/sdk-session-locks.js';
import { migrateConversationLegacySession } from '../dist/agent/session-store-migration.js';
import { getCopilotClientPid } from '../dist/agent/copilot-client.js';
import { buildSelfUpdateChain } from '../dist/self-update.js';

test('listInuseLocks classifies owned Copilot CLI child PIDs as isMine instead of foreignLive', async (t) => {
  const root = mkdtempSync(join(tmpdir(), 'twin-sdk-locks-'));
  const child = spawn(process.execPath, ['-e', 'setInterval(() => {}, 1000)'], { stdio: 'ignore' });
  const foreign = spawn(process.execPath, ['-e', 'setInterval(() => {}, 1000)'], { stdio: 'ignore' });
  t.after(() => {
    try { child.kill('SIGKILL'); } catch { /* already dead */ }
    try { foreign.kill('SIGKILL'); } catch { /* already dead */ }
    rmSync(root, { recursive: true, force: true });
  });
  assert.ok(child.pid && foreign.pid);

  const sessionId = 'session-lock-ownership';
  const sessionDir = join(root, 'session-state', sessionId);
  mkdirSync(sessionDir, { recursive: true });
  writeFileSync(join(sessionDir, `inuse.${process.pid}.lock`), String(process.pid));
  writeFileSync(join(sessionDir, `inuse.${child.pid}.lock`), String(child.pid));
  writeFileSync(join(sessionDir, `inuse.${foreign.pid}.lock`), String(foreign.pid));

  const withoutOwned = await listInuseLocks(sessionId, root);
  const summaryWithout = summarizeLocks(sessionId, withoutOwned);
  assert.deepEqual(
    summaryWithout.foreignLive.map((l) => l.pid).sort((a, b) => a - b),
    [child.pid, foreign.pid].sort((a, b) => a - b),
    'without ownedPids, child PID is reported as foreign',
  );

  const withOwned = await listInuseLocks(sessionId, root, { ownedPids: [child.pid] });
  const summaryWith = summarizeLocks(sessionId, withOwned);
  assert.equal(withOwned.find((l) => l.pid === process.pid)?.isMine, true);
  assert.equal(withOwned.find((l) => l.pid === child.pid)?.isMine, true);
  assert.equal(withOwned.find((l) => l.pid === foreign.pid)?.isMine, false);
  assert.deepEqual(
    summaryWith.foreignLive.map((l) => l.pid),
    [foreign.pid],
    'owned CLI child PID must not be misclassified as FOREIGN live process',
  );
});

test('startup requires an exclusive, matching marker pair in the saved directory', { skip: process.platform !== 'win32' }, async t => {
  const root = mkdtempSync(join(tmpdir(), 'twin-sdk-locks-'));
  t.after(() => rmSync(root, { recursive: true, force: true }));
  const sessionId = randomUUID(), dir = join(root, 'session-state', sessionId);
  mkdirSync(dir, { recursive: true });
  const lock = join(dir, 'inuse.2147483644.lock'), hold = join(dir, 'inuse.2147483644.hold');
  writeFileSync(lock, '2147483644\n');
  const snapshot = await listInuseLocks(sessionId, root);
  const reclaim = (id = sessionId) => reclaimDeadSdkLocks(id, root, snapshot);
  await reclaim();
  assert.deepEqual(readdirSync(dir), ['inuse.2147483644.lock']);
  writeFileSync(hold, '');
  const pair = ['inuse.2147483644.hold', 'inuse.2147483644.lock'];
  const owned = await listInuseLocks(sessionId, root, { ownedPids: [2147483644] });
  assert.deepEqual(await reclaimDeadSdkLocks(sessionId, root, owned), []);
  const active = join(dir, `inuse.${process.pid}.lock`);
  writeFileSync(active, String(process.pid));
  assert.deepEqual(await reclaimDeadSdkLocks(sessionId, root, await listInuseLocks(sessionId, root)), []);
  rmSync(active);
  assert.deepEqual(readdirSync(dir).sort(), pair);
  for (const file of [lock, hold]) {
    const fd = openSync(file, 'r');
    try { await reclaim(); } finally { closeSync(fd); }
    assert.deepEqual(readdirSync(dir).sort(), pair);
  }
  writeFileSync(lock, '1234\n');
  await reclaim();
  assert.deepEqual(readdirSync(dir).sort(), pair);
  writeFileSync(lock, '2147483644\n');
  const otherLink = join(root, 'other');
  linkSync(lock, otherLink);
  await reclaim();
  assert.deepEqual(readdirSync(dir).sort(), pair);
  rmSync(otherLink);
  writeFileSync(hold, 'unexpected');
  await reclaim();
  assert.deepEqual(readdirSync(dir).sort(), pair);
  writeFileSync(hold, '');
  const alias = randomUUID();
  symlinkSync(dir, join(root, 'session-state', alias), 'junction');
  await reclaim(alias);
  await reclaim(`..\\session-state\\${sessionId}`);
  assert.deepEqual(readdirSync(dir).sort(), pair);
  const results = await Promise.all([reclaim(), reclaim()]);
  assert.equal(results.flat().filter(r => r.result === 'removed').length, 1);
  assert.deepEqual(readdirSync(dir), []);
});

test('Windows short store paths expand without accepting a redirected session', { skip: process.platform !== 'win32' }, async t => {
  const root = mkdtempSync(join(tmpdir(), 'twin-sdk-short-directory-'));
  t.after(() => rmSync(root, { recursive: true, force: true }));
  const { load } = await import('koffi');
  const shortPath = load('kernel32.dll').func('uint32_t __stdcall GetShortPathNameW(str16, void *, uint32_t)');
  const buf = Buffer.alloc(2048);
  const length = shortPath(root, buf, buf.length / 2);
  assert.ok(length && length < buf.length / 2);
  const short = buf.toString('utf16le', 0, length * 2);
  if (!short.includes('~')) return t.skip('8.3 aliases disabled on this volume');
  const id = randomUUID(), redirected = randomUUID(), dir = join(root, 'session-state', id);
  mkdirSync(dir, { recursive: true });
  symlinkSync(dir, join(root, 'session-state', redirected), 'junction');
  writeFileSync(join(dir, 'inuse.2147483644.lock'), '2147483644\n');
  writeFileSync(join(dir, 'inuse.2147483644.hold'), '');
  const cleanup = async sid => reclaimDeadSdkLocks(sid, short, await listInuseLocks(sid, short));
  await cleanup(redirected);
  assert.equal(readdirSync(dir).length, 2);
  assert.deepEqual(await cleanup(id), [{ pid: 2147483644, result: 'removed' }]);
  assert.deepEqual(readdirSync(dir), []);
});

test('unknown or newly reused PID never permits startup cleanup', async t => {
  const root = mkdtempSync(join(tmpdir(), 'twin-sdk-locks-'));
  t.after(() => rmSync(root, { recursive: true, force: true }));
  const sessionId = randomUUID(), dir = join(root, 'session-state', sessionId);
  mkdirSync(dir, { recursive: true });
  const pid = 2147483644;
  writeFileSync(join(dir, `inuse.${pid}.lock`), String(pid));
  writeFileSync(join(dir, `inuse.${pid}.hold`), '');
  const kill = process.kill;
  let status = 'EACCES', probes = 0;
  t.mock.method(process, 'kill', (target, signal) => {
    if (target !== pid || signal !== 0) return kill(target, signal);
    if (++probes === 3) return true;
    throw Object.assign(new Error(status), { code: status });
  });
  const unknown = await listInuseLocks(sessionId, root);
  assert.equal(summarizeLocks(sessionId, unknown).staleCount, 0);
  assert.deepEqual(await reclaimDeadSdkLocks(sessionId, root, unknown), []);
  status = 'ESRCH';
  probes = 0;
  const stale = await listInuseLocks(sessionId, root);
  const results = await reclaimDeadSdkLocks(sessionId, root, stale);
  if (process.platform === 'win32') assert.equal(results[0].result, 'death-unconfirmed');
  else assert.deepEqual(results, []);
  assert.equal(readdirSync(dir).length, 2);
});

test('an inconclusive hold probe prevents moving a legacy session', async t => {
  const root = mkdtempSync(join(tmpdir(), 'twin-sdk-migration-'));
  t.after(() => rmSync(root, { recursive: true, force: true }));
  const sessionId = randomUUID();
  const legacyRoot = join(root, 'legacy');
  const sessionConfigDirectory = join(legacyRoot, 'store');
  const dir = join(sessionConfigDirectory, 'session-state', sessionId);
  mkdirSync(dir, { recursive: true });
  writeFileSync(join(dir, 'events.jsonl'), '');
  writeFileSync(join(dir, 'inuse.2147483644.hold'), '');
  const kill = process.kill;
  t.mock.method(process, 'kill', (pid, signal) => {
    if (pid !== 2147483644 || signal !== 0) return kill(pid, signal);
    throw Object.assign(new Error('Unverified'), { code: 'EACCES' });
  });
  const outcome = await migrateConversationLegacySession({ id: 'fixture', sessionConfigDirectory }, {
    legacyRoot, configuredConfigDir: join(root, 'target'),
    sessions: { get: () => ({ mainSessionId: sessionId }) },
    conversations: { setSessionConfigDirectory: () => assert.fail('Saved store must not change') },
  });
  assert.equal(outcome.status, 'skipped_locked');
  assert.deepEqual(readdirSync(dir).sort(), ['events.jsonl', 'inuse.2147483644.hold']);
});

test('getCopilotClientPid returns only live unexited child PIDs', () => {
  assert.equal(getCopilotClientPid({ cliProcess: { pid: 12345, exitCode: null, signalCode: null } }), 12345);
  assert.equal(getCopilotClientPid({ cliProcess: { pid: 12345 } }), 12345);
  assert.equal(getCopilotClientPid({ cliProcess: { pid: 12345, exitCode: 0, signalCode: null } }), null);
  assert.equal(getCopilotClientPid({ cliProcess: { pid: 12345, exitCode: null, signalCode: 'SIGKILL' } }), null);
  assert.equal(getCopilotClientPid({ cliProcess: { pid: 0 } }), null);
  assert.equal(getCopilotClientPid({}), null);
  assert.equal(getCopilotClientPid(null), null);
});

test('buildSelfUpdateChain omits --force on win32 and posix so restart drains SDK occupancy locks', () => {
  const win = buildSelfUpdateChain({
    dataDir: 'C:/data/my bot',
    port: 7321,
    relayUrl: 'https://relay.example.test',
    platform: 'win32',
  });
  assert.equal(win.command, 'cmd');
  assert.equal(win.args[0], '/c');
  assert.ok(win.args[1].includes(' && twin restart '));
  assert.ok(win.args[1].includes('--data "C:/data/my bot"'));
  assert.ok(win.args[1].includes('--port 7321'));
  assert.ok(!win.args[1].includes('--force'), 'win32 restart must omit --force');

  const posix = buildSelfUpdateChain({
    dataDir: '/home/user/my bot',
    platform: 'linux',
  });
  assert.equal(posix.command, 'sh');
  assert.equal(posix.args[0], '-c');
  assert.ok(posix.args[1].includes("--data '/home/user/my bot'"));
  assert.ok(!posix.args[1].includes('--force'), 'posix restart must omit --force');
});
