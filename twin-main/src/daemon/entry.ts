#!/usr/bin/env node
// Copyright (c) Microsoft Corporation.
// Licensed under the MIT License.

// Minimal detached process entrypoint for per-dataRoot twin-daemon.
// Deliberately avoids importing Copilot SDK, Express Console, or better-sqlite3.

import { join, resolve } from 'node:path';
import { configureLogDir, getLogger } from '../log.js';
import { startDaemonServer } from './server.js';

const log = getLogger('daemon-entry');

function parseArgs(argv: string[]): { dataRoot: string; disableDevtunnel: boolean; autoExitOnEmpty: boolean } {
  let dataRoot = '';
  let disableDevtunnel = false;
  let autoExitOnEmpty = true;
  for (let i = 0; i < argv.length; i++) {
    const arg = argv[i];
    if (arg === '--data-root' && argv[i + 1]) {
      dataRoot = argv[++i];
    } else if (arg === '--disable-devtunnel') {
      disableDevtunnel = true;
    } else if (arg === '--no-auto-exit') {
      autoExitOnEmpty = false;
    }
  }
  if (!dataRoot) {
    throw new Error('twin-daemon requires --data-root <dir>');
  }
  return { dataRoot: resolve(dataRoot), disableDevtunnel, autoExitOnEmpty };
}

async function main(): Promise<void> {
  const opts = parseArgs(process.argv.slice(2));
  configureLogDir(join(opts.dataRoot, '.daemon-logs'));

  const handle = await startDaemonServer({
    dataRoot: opts.dataRoot,
    disableDevtunnel: opts.disableDevtunnel,
    migrateLegacyConfig: false,
    autoExitOnEmpty: opts.autoExitOnEmpty,
    onAutoExit: () => process.exit(0),
  });

  const shutdown = (signal: string) => {
    log.info('twin-daemon received signal', { signal, pid: process.pid });
    void handle.stop().finally(() => process.exit(0));
  };
  process.once('SIGINT', () => shutdown('SIGINT'));
  process.once('SIGTERM', () => shutdown('SIGTERM'));
}

void main().catch((err) => {
  // eslint-disable-next-line no-console
  console.error(`[twin-daemon] fatal: ${(err as Error).message}`);
  process.exit(1);
});
