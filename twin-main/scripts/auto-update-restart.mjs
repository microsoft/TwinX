import { spawn } from 'node:child_process';
import { writeFile, rename } from 'node:fs/promises';
import { setTimeout as sleep } from 'node:timers/promises';
import { pathToFileURL } from 'node:url';

export async function waitForActivation({
  port,
  version,
  botAppId,
  attempts = 60,
  intervalMs = 2000,
  mismatchFailAttempts = 5,
  fetchFn = fetch,
  sleepFn = sleep,
}) {
  let lastHealth = null;
  let lastOtherHealth = null;
  let consecutiveMismatch = 0;
  for (let attempt = 0; attempt < attempts; attempt++) {
    await sleepFn(intervalMs);
    let health;
    try {
      const response = await fetchFn(`http://127.0.0.1:${port}/api/healthz`, { signal: AbortSignal.timeout(2000) });
      if (response.ok) health = await response.json();
    } catch { /* startup has not bound the port yet */ }
    if (health?.ok && health.version === version && health.botAppId === botAppId) {
      lastHealth = health;
      consecutiveMismatch = 0;
      if (health.relayConnected && health.uiMounted !== false && !health.restartError && !health.lastConnectError) {
        return { ok: true, version, pid: health.pid, at: Date.now() };
      }
    } else if (health?.ok) {
      lastOtherHealth = health;
      consecutiveMismatch += 1;
      if (mismatchFailAttempts > 0 && consecutiveMismatch >= mismatchFailAttempts) {
        const otherVer = health.version ?? 'unknown';
        const otherPid = health.pid != null ? ` (PID ${health.pid})` : '';
        return {
          ok: false,
          version,
          error: `Version ${version} could not take over port ${port}: version ${otherVer}${otherPid} is still responding on http://127.0.0.1:${port}/api/healthz`,
          ...(health.pid !== undefined ? { conflictingPid: health.pid } : {}),
          ...(health.version !== undefined ? { conflictingVersion: health.version } : {}),
          at: Date.now(),
        };
      }
    } else {
      consecutiveMismatch = 0;
    }
  }
  const detail = lastHealth?.restartError || lastHealth?.lastConnectError || null;
  const timeoutSec = Math.max(1, Math.round((attempts * intervalMs) / 1000));
  const pidNote = lastHealth?.pid != null ? ` (PID ${lastHealth.pid})` : '';
  const mismatchNote = !lastHealth && lastOtherHealth
    ? `: port ${port} is still serving version ${lastOtherHealth.version ?? 'unknown'}${lastOtherHealth.pid != null ? ` (PID ${lastOtherHealth.pid})` : ''}`
    : '';
  const message = detail
    ? `Version ${version} started${pidNote} but did not reconnect within ${timeoutSec} seconds: ${detail}`
    : `Version ${version} did not reconnect within ${timeoutSec} seconds${mismatchNote}`;
  return {
    ok: false,
    version,
    error: message,
    ...(lastHealth?.pid !== undefined ? { pid: lastHealth.pid } : {}),
    ...(lastHealth?.lastConnectError ? { lastConnectError: lastHealth.lastConnectError } : {}),
    ...(lastHealth?.restartError ? { restartError: lastHealth.restartError } : {}),
    at: Date.now(),
  };
}

async function main() {
  const [entry, dataDir, port, version, botAppId, resultPath] = process.argv.slice(2);
  async function saveResult(result) {
    const temp = `${resultPath}.${process.pid}.tmp`;
    await writeFile(temp, JSON.stringify(result));
    await rename(temp, resultPath);
  }
  try {
    let stderrTail = '';
    const code = await new Promise((resolve, reject) => {
      const child = spawn(process.execPath, [entry, 'restart', '--data', dataDir, '--port', port], {
        stdio: ['ignore', 'inherit', 'pipe'], windowsHide: true,
      });
      child.stderr?.on('data', (chunk) => {
        process.stderr.write(chunk);
        stderrTail = (stderrTail + chunk.toString('utf8')).slice(-1000);
      });
      child.once('error', reject);
      child.once('exit', resolve);
    });
    if (code !== 0) {
      const detail = stderrTail.trim().split(/\r?\n/).filter(Boolean).pop();
      throw new Error(detail ? `Restart exited ${code}: ${detail}` : `Restart exited ${code}`);
    }
    const result = await waitForActivation({ port, version, botAppId });
    await saveResult(result);
    if (result.ok) {
      console.log(`Automatic update activated ${version}, PID ${result.pid}`);
      process.exit(0);
    }
    console.error(new Error(result.error));
    process.exitCode = 1;
  } catch (error) {
    await saveResult({ ok: false, version, error: error.message, at: Date.now() });
    console.error(error);
    process.exitCode = 1;
  }
}

if (process.argv[1] && import.meta.url === pathToFileURL(process.argv[1]).href) {
  await main();
}
