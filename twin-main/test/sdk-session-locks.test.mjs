import test from 'node:test';
import assert from 'node:assert/strict';
import { mkdtempSync, mkdirSync, writeFileSync, rmSync } from 'node:fs';
import { tmpdir } from 'node:os';
import { join } from 'node:path';
import { spawn } from 'node:child_process';
import { listInuseLocks, summarizeLocks } from '../dist/agent/sdk-session-locks.js';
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
