// Copyright (c) Microsoft Corporation.
// Licensed under the MIT License.

import { execFile, spawn } from 'node:child_process';
import { createWriteStream } from 'node:fs';
import { mkdir, writeFile } from 'node:fs/promises';
import { join } from 'node:path';
import { fileURLToPath } from 'node:url';
import { cleanChildEnv, productRequire, productUrl } from './env.mjs';

const hostScript = fileURLToPath(new URL('./client-host.mjs', import.meta.url));

export function isPidAlive(pid) {
  if (!pid) return false;
  try {
    process.kill(pid, 0);
    return true;
  } catch {
    return false;
  }
}

export async function startLocalClient(bot, runDir, relayUrl, token, { reuseData = false, port } = {}) {
  const cfg = {
    ...bot.config,
    relayUrl,
    relayPublicBaseUrl: relayUrl,
    importedAt: Date.now(),
  };
  const data = join(runDir, 'bots', cfg.botAppId);
  await mkdir(data, { recursive: true });

  const freshOnboarding = Boolean(bot.freshOnboarding) && !reuseData;
  if (!reuseData && !freshOnboarding) {
    await writeFile(join(data, 'config.json'), JSON.stringify(cfg, null, 2));
  }
  if (!reuseData) {
    const overrides = {
      autoStart: false,
      shortcutsBootstrappedAt: Date.now(),
      guardrailSetupPrompt: { enabled: false },
      ...bot.overrides,
    };
    await writeFile(join(data, 'local-overrides.json'), JSON.stringify(overrides, null, 2));
  }
  if (freshOnboarding) {
    const JSZip = productRequire('twin-main')('jszip');
    const { readBundle, resolveConfigPaths, writeBundle } = await import(productUrl('twin-main', 'dist/config.js'));
    const zip = new JSZip();
    zip.file('twin-config.json', JSON.stringify(cfg));
    const buf = await zip.generateAsync({ type: 'nodebuffer' });
    await writeBundle(resolveConfigPaths(data), await readBundle(buf));
  }

  const logPath = join(data, 'client.log');
  const output = createWriteStream(logPath, { flags: reuseData ? 'a' : 'w' });
  const child = spawn(process.execPath, [hostScript], {
    cwd: data,
    windowsHide: true,
    stdio: ['ignore', 'pipe', 'pipe', 'ipc'],
    env: cleanChildEnv({ TWIN_ORCHESTRATOR_URL: '[]' }),
  });
  child.stdout.pipe(output, { end: false });
  child.stderr.pipe(output, { end: false });
  const closed = new Promise((resolveClose) => child.once('close', () => resolveClose()));

  const ready = new Promise((resolveReady, rejectReady) => {
    const timeout = setTimeout(() => {
      rejectReady(new Error(`Client startup timed out (${cfg.displayName}); see ${logPath}`));
    }, 60_000);
    child.once('error', (err) => {
      clearTimeout(timeout);
      rejectReady(err);
    });
    child.once('exit', (code) => {
      clearTimeout(timeout);
      rejectReady(new Error(`Client exited prematurely (${code}) for ${cfg.displayName}; see ${logPath}`));
    });
    child.on('message', (msg) => {
      if (!msg || typeof msg !== 'object') return;
      if (msg.error) {
        clearTimeout(timeout);
        rejectReady(new Error(String(msg.error)));
      } else if (msg.ready === true && typeof msg.port === 'number' && msg.port > 0) {
        clearTimeout(timeout);
        resolveReady({ port: msg.port });
      }
    });
  });

  child.send({
    data,
    token,
    ownerOid: cfg.ownerOid,
    ownerUpn: cfg.ownerUpn,
    ...(port ? { port } : {}),
  });

  const close = async () => {
    if (!child.pid || child.exitCode !== null || child.signalCode !== null) {
      await closed;
      await new Promise((done) => output.end(done));
      return;
    }
    if (child.connected) child.send({ stop: true });
    else child.kill();

    let killTimer;
    let limitTimer;
    const forced = new Promise((_, rejectClose) => {
      killTimer = setTimeout(() => {
        if (child.exitCode !== null || child.signalCode !== null) return;
        if (process.platform === 'win32') {
          execFile('taskkill', ['/PID', String(child.pid), '/T', '/F'], () => {});
        } else {
          child.kill('SIGKILL');
        }
      }, 10_000);
      limitTimer = setTimeout(() => {
        rejectClose(new Error(`Client process ${child.pid} did not terminate cleanly.`));
      }, 15_000);
    });
    try {
      await Promise.race([closed, forced]);
    } finally {
      clearTimeout(killTimer);
      clearTimeout(limitTimer);
      await new Promise((done) => output.end(done));
    }
  };

  try {
    const bound = await ready;
    return {
      botAppId: cfg.botAppId,
      name: cfg.displayName,
      ownerOid: cfg.ownerOid,
      ownerUpn: cfg.ownerUpn,
      data,
      logPath,
      pid: child.pid,
      port: bound.port,
      url: `http://127.0.0.1:${bound.port}`,
      close,
    };
  } catch (error) {
    await close().catch(() => {});
    throw error;
  }
}
