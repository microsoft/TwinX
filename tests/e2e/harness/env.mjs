// Copyright (c) Microsoft Corporation.
// Licensed under the MIT License.

import { createServer } from 'node:net';
import { createRequire } from 'node:module';
import { join, resolve } from 'node:path';
import { fileURLToPath, pathToFileURL } from 'node:url';

export const repoRoot = resolve(fileURLToPath(new URL('../../..', import.meta.url)));

export function productUrl(component, file) {
  return pathToFileURL(join(repoRoot, component, file)).href;
}

export function productRequire(component) {
  return createRequire(join(repoRoot, component, 'package.json'));
}

/**
 * Strip inherited COPILOT_* and TWIN_* environment variables so child twin-main
 * processes always resolve TwinX's own bundled Copilot CLI and never inherit
 * host session overrides or data paths.
 */
export function cleanChildEnv(extra = {}) {
  const env = {};
  for (const [key, value] of Object.entries(process.env)) {
    if (value === undefined) continue;
    if (/^(?:COPILOT|TWIN)_/i.test(key)) continue;
    env[key] = value;
  }
  return {
    ...env,
    TWIN_NO_OPEN: '1',
    ...extra,
  };
}

export async function availablePort() {
  const socket = createServer();
  await new Promise((resolvePort, reject) => {
    socket.once('error', reject);
    socket.listen(0, '127.0.0.1', resolvePort);
  });
  const address = socket.address();
  if (!address || typeof address === 'string') {
    throw new Error('Failed to reserve loopback port.');
  }
  const { port } = address;
  await new Promise((resolveClose, reject) => {
    socket.close((err) => (err ? reject(err) : resolveClose()));
  });
  return port;
}

export function asObject(value, label = 'value') {
  if (!value || typeof value !== 'object' || Array.isArray(value)) {
    throw new Error(`Expected object for ${label}.`);
  }
  return value;
}
