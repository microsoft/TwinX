// Copyright (c) Microsoft Corporation.
// Licensed under the MIT License.

import { spawn, type ChildProcess } from 'node:child_process';

export interface OpenCommand {
  cmd: string;
  args: string[];
}

export function resolvePortalOpenCommand(
  url: string,
  platform: NodeJS.Platform = process.platform,
  env: NodeJS.ProcessEnv = process.env,
): OpenCommand | null {
  if (platform === 'win32') return { cmd: 'cmd', args: ['/c', 'start', '', url] };
  if (platform === 'darwin') return { cmd: 'open', args: [url] };
  if (platform === 'linux') {
    if (env.WSL_DISTRO_NAME || env.WSL_INTEROP) {
      return { cmd: 'cmd.exe', args: ['/c', 'start', '', url] };
    }
    if (env.DISPLAY || env.WAYLAND_DISPLAY) {
      return { cmd: 'xdg-open', args: [url] };
    }
    return null;
  }
  return null;
}

export function openUrlInBrowser(
  url: string,
  log: { info: (msg: string, meta?: Record<string, unknown>) => void; warn: (msg: string, meta?: Record<string, unknown>) => void },
  opts?: {
    platform?: NodeJS.Platform;
    env?: NodeJS.ProcessEnv;
    spawnFn?: typeof spawn;
  },
): void {
  const command = resolvePortalOpenCommand(url, opts?.platform, opts?.env);
  if (!command) {
    log.info('[boot] no local browser launcher detected — open manually', { url });
    return;
  }
  const runSpawn = opts?.spawnFn ?? spawn;
  try {
    // windowsHide avoids flashing an empty console window on Windows.
    const child: ChildProcess = runSpawn(command.cmd, command.args, {
      detached: true,
      stdio: 'ignore',
      windowsHide: true,
    });
    child.once('error', (err) => {
      log.warn('[boot] could not open browser — open it manually', { url, cmd: command.cmd, err: err.message });
    });
    child.once('spawn', () => {
      log.info('[boot] opened portal in browser', { url });
    });
    child.unref();
  } catch (err) {
    log.warn('[boot] could not open browser — open it manually', { url, cmd: command.cmd, err: (err as Error).message });
  }
}
