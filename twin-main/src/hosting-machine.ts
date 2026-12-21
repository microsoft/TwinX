// Copyright (c) Microsoft Corporation.
// Licensed under the MIT License.

import { execFile } from 'node:child_process';
import { hostname } from 'node:os';
import { win32 } from 'node:path';
import { open } from 'node:fs/promises';
import { promisify } from 'node:util';
import { getLogger } from './log.js';

const exec = promisify(execFile);
const log = getLogger('hosting-machine');
const ENVIRONMENT_KEY = 'HKLM\\SYSTEM\\CurrentControlSet\\Control\\Session Manager\\Environment';
const SERVICE_KEY = 'HKLM\\SYSTEM\\CurrentControlSet\\Services\\Microsoft Dev Box Agent';
const GUID = /^[a-f0-9]{8}(?:-[a-f0-9]{4}){3}-[a-f0-9]{12}$/i;
const NAME = /^[a-z0-9][a-z0-9_.-]{0,62}$/i;
const MAX_CONFIG_BYTES = 65_536;
const LOOKUP_TIMEOUT_MS = 3500;

export function devBoxNameFromDataplaneId(value: unknown): string | null {
  if (typeof value !== 'string' || value.length > 512) return null;
  const parts = value.split(':');
  return parts.length === 5 && GUID.test(parts[0]) && GUID.test(parts[3])
    && [parts[1], parts[2], parts[4]].every(part => NAME.test(part)) ? parts[4] : null;
}

export function devBoxConfigPath(imagePath: string, programFiles: string): string | null {
  const match = /^"([^"\r\n]+)"\s+--environment\s+Production\s*$/i.exec(imagePath);
  if (!match || !/^[a-z]:\\/i.test(programFiles) || !/^[a-z]:\\/i.test(match[1])) return null;
  const root = win32.join(programFiles, 'Microsoft Dev Box Agent');
  const relative = win32.relative(root, match[1]);
  if (win32.isAbsolute(relative) || relative === '..' || relative.startsWith('..\\')
    || win32.basename(match[1]).toLowerCase() !== 'microsoft.devcenter.devboxagent.exe') return null;
  return win32.join(win32.dirname(match[1]), 'appsettings.Production.json');
}

async function readRegistry(key: string, name: string, signal?: AbortSignal): Promise<string | null> {
  try {
    const { stdout } = await exec('reg.exe', ['query', key, '/v', name, '/reg:64'], {
      windowsHide: true, timeout: 1500, maxBuffer: 8192, signal,
    });
    const value = stdout.split(/\r?\n/).find(line => line.trimStart().startsWith(`${name} `));
    return value?.match(/\sREG_(?:EXPAND_)?SZ\s+(.+)$/)?.[1].trim() ?? null;
  } catch (error) {
    log.info('registry identity field unavailable', { key, name, code: (error as NodeJS.ErrnoException).code });
    return null;
  }
}

export async function readDevBoxAgentConfig(path: string, signal?: AbortSignal): Promise<unknown> {
  signal?.throwIfAborted();
  const file = await open(path, 'r');
  try {
    signal?.throwIfAborted();
    const metadata = await file.stat();
    if (!metadata.isFile() || metadata.size > MAX_CONFIG_BYTES) throw new Error('Invalid Dev Box Agent metadata file size.');
    // Cap the actual read too: the file can grow after stat().
    const bytes = Buffer.alloc(MAX_CONFIG_BYTES + 1);
    let length = 0;
    while (length < bytes.length) {
      signal?.throwIfAborted();
      const { bytesRead } = await file.read(bytes, length, bytes.length - length, length);
      if (!bytesRead) break;
      length += bytesRead;
    }
    signal?.throwIfAborted();
    if (length > MAX_CONFIG_BYTES) throw new Error('Dev Box Agent metadata exceeds size limit.');
    return parseDevBoxAgentConfig(bytes.subarray(0, length));
  } finally {
    await file.close();
  }
}

export function parseDevBoxAgentConfig(bytes: Uint8Array): unknown {
  const encoding = bytes[0] === 0xff && bytes[1] === 0xfe ? 'utf-16le'
    : bytes[0] === 0xfe && bytes[1] === 0xff ? 'utf-16be' : 'utf-8';
  log.info('Dev Box Agent metadata read', { bytes: bytes.length, encoding });
  return JSON.parse(new TextDecoder(encoding, { fatal: true }).decode(bytes));
}

export async function resolveHostingMachineName(deps: {
  platform?: string;
  hostname?: () => string;
  readRegistry?: typeof readRegistry;
  readConfig?: typeof readDevBoxAgentConfig;
} = {}): Promise<string | undefined> {
  let fallback: string | undefined;
  try {
    const name = (deps.hostname ?? hostname)();
    if (typeof name === 'string' && name.length > 0 && name.length <= 128 && !/[\u0000-\u001f\u007f-\u009f]/.test(name)) {
      fallback = name;
    } else {
      log.warn('OS hostname is not valid display metadata; omitting fallback');
    }
  } catch (error) {
    log.warn('OS hostname unavailable; hosting metadata may be omitted', { errorType: error instanceof Error ? error.name : typeof error });
  }
  if ((deps.platform ?? process.platform) !== 'win32') return fallback;
  const registry = deps.readRegistry ?? readRegistry;
  const controller = new AbortController();
  const { signal } = controller;
  let timer: NodeJS.Timeout | undefined;
  const lookup = async (): Promise<string | null> => {
    const marker = await registry(ENVIRONMENT_KEY, 'IsDevBox', signal);
    signal.throwIfAborted();
    if (marker?.trim().toLowerCase() === 'true') {
      const [image, programFiles] = await Promise.all([
        registry(SERVICE_KEY, 'ImagePath', signal),
        registry('HKLM\\SOFTWARE\\Microsoft\\Windows\\CurrentVersion', 'ProgramFilesDir', signal),
      ]);
      signal.throwIfAborted();
      const path = image && programFiles ? devBoxConfigPath(image, programFiles) : null;
      if (path) {
        const value = await (deps.readConfig ?? readDevBoxAgentConfig)(path, signal);
        signal.throwIfAborted();
        const agent = value && typeof value === 'object' && 'DevBoxAgent' in value ? value.DevBoxAgent : null;
        const metadata = agent && typeof agent === 'object' && 'metadata' in agent ? agent.metadata : null;
        const name = devBoxNameFromDataplaneId(metadata && typeof metadata === 'object' && 'devBoxDataplaneId' in metadata
          ? metadata.devBoxDataplaneId : null);
        if (name) return name;
      }
      log.warn('Dev Box name unavailable; using OS hostname', { hostname: fallback });
    }
    return null;
  };
  try {
    const name = await Promise.race([
      lookup(),
      new Promise<never>((_resolve, reject) => {
        timer = setTimeout(() => {
          controller.abort();
          reject(new Error('Dev Box identity lookup timed out'));
        }, LOOKUP_TIMEOUT_MS);
      }),
    ]);
    if (name) {
      log.info('hosting machine resolved', { source: 'devbox-agent', name });
      return name;
    }
  } catch (error) {
    log.warn('Dev Box identity lookup failed; using OS hostname', {
      errorType: error instanceof Error ? error.name : typeof error,
      timedOut: signal.aborted,
    });
  } finally {
    clearTimeout(timer);
  }
  if (fallback) log.info('hosting machine resolved', { source: 'os-hostname', name: fallback });
  return fallback;
}
