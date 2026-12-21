// Copyright (c) Microsoft Corporation.
// Licensed under the MIT License.

// Process lifecycle helpers for restarting the local Twin client and launching
// new-bot onboarding. Source-only TwinX disables binary self-update by default.

import { spawn } from 'node:child_process';
import { fileURLToPath } from 'node:url';
import { getLogger } from './log.js';
import { refreshWindowsRestartEnv } from './env/windows-env.js';

const log = getLogger('self-update');

export interface RestartLaunch {
  command: string;
  args: string[];
  env: NodeJS.ProcessEnv;
}

/**
 * Build the launch for `twin start` on a specific bot data dir + port.
 *
 * Reuses the CURRENT node executable + entry script (`process.argv[1]`). In the
 * self-update chain the `twin restart` process is ALREADY the freshly-installed
 * bundle (the shim was re-pointed by `twin update` before `restart` resolved),
 * so relaunching via its own script path boots the new bundle. Pure +
 * injectable for tests.
 */
export function buildRestartLaunch(opts: {
  dataDir: string;
  port?: number | null;
  force?: boolean;
  execPath?: string;
  scriptPath?: string;
  noOpen?: boolean;
  baseEnv?: NodeJS.ProcessEnv;
}): RestartLaunch {
  const execPath = opts.execPath ?? process.execPath;
  const scriptPath = opts.scriptPath ?? process.argv[1] ?? '';
  const args = [scriptPath, 'start', '--data', opts.dataDir];
  if (opts.port != null && Number.isFinite(opts.port) && opts.port > 0) {
    args.push('--port', String(opts.port));
  }
  if (opts.force) args.push('--force');
  const env: NodeJS.ProcessEnv = opts.baseEnv !== undefined
    ? { ...opts.baseEnv }
    : refreshWindowsRestartEnv(process.env);
  if (opts.noOpen !== false) env.TWIN_NO_OPEN = '1';
  return { command: execPath, args, env };
}

/** Build the launch for `twin start --onboard` against a data root. Pure + injectable for tests. */
export function buildOnboardLaunch(opts: {
  dataRoot: string;
  execPath?: string;
  scriptPath?: string;
  noOpen?: boolean;
  baseEnv?: NodeJS.ProcessEnv;
}): RestartLaunch {
  const execPath = opts.execPath ?? process.execPath;
  const scriptPath = opts.scriptPath ?? process.argv[1] ?? '';
  const args = [scriptPath, 'start', '--onboard', '--data-root', opts.dataRoot];
  const env: NodeJS.ProcessEnv = opts.baseEnv !== undefined
    ? { ...opts.baseEnv }
    : refreshWindowsRestartEnv(process.env);
  // Explicit single-bot env overrides would bypass `--onboard` root selection.
  delete env.TWIN_DATA_DIR;
  delete env.TWIN_BOT;
  if (opts.noOpen === true) env.TWIN_NO_OPEN = '1';
  else delete env.TWIN_NO_OPEN;
  return { command: execPath, args, env };
}

/** Launch a detached `twin start --onboard` process to add another bot on this machine. */
export async function triggerOnboardNewBot(
  target: { dataRoot: string; noOpen?: boolean },
  spawnFn: typeof spawn = spawn,
): Promise<{ pid: number | null }> {
  const launch = buildOnboardLaunch({ ...target, scriptPath: fileURLToPath(new URL('./index.js', import.meta.url)) });
  log.info('launching onboarding for a new bot', { dataRoot: target.dataRoot });
  try {
    const child = spawnFn(launch.command, launch.args, {
      detached: true,
      stdio: 'ignore',
      env: launch.env,
      windowsHide: true,
    });
    await new Promise<void>((resolve, reject) => {
      child.once('error', reject);
      child.once('spawn', resolve);
    });
    child.unref();
    return { pid: child.pid ?? null };
  } catch (err) {
    log.error('new-bot onboarding launch failed', { err: (err as Error).message });
    throw err;
  }
}

/** Restart this client after its HTTP response has finished; never update the bundle. */
export async function triggerSelfRestart(
  target: { dataDir: string; port: number },
  spawnFn: typeof spawn = spawn,
): Promise<void> {
  const launch = buildRestartLaunch({ ...target, scriptPath: fileURLToPath(new URL('./index.js', import.meta.url)) });
  launch.args[1] = 'restart';
  log.info('launching client restart', { dataDir: target.dataDir, port: target.port });
  try {
    const child = spawnFn(launch.command, launch.args, {
      detached: true,
      stdio: 'ignore',
      env: launch.env,
      windowsHide: true,
    });
    await new Promise<void>((resolve, reject) => {
      child.once('error', reject);
      child.once('spawn', resolve);
    });
    child.unref();
  } catch (err) {
    log.error('client restart launch failed', { err: (err as Error).message });
    throw err;
  }
}
