// Copyright (c) Microsoft Corporation.
// Licensed under the MIT License.

import { realpathSync, statfsSync } from 'node:fs';
import { getLogger } from './log.js';

const log = getLogger('local-disk');
export const LOCAL_DISK_MIN_FREE_BYTES = 2 * 1024 ** 3;

interface DiskTarget {
  path: string;
  availableBytes: number;
  requiredBytes: number;
}

export interface LocalDiskOptions {
  initialEstimateBytes?: number;
  /** In-process filesystem probe for tests; never accepted over HTTP. */
  probe?: (path: string) => number;
}

export class LocalDiskError extends Error {
  constructor(
    readonly code: 'LOCAL_DISK_SPACE' | 'LOCAL_DISK_CHECK_FAILED',
    message: string,
    readonly targets: DiskTarget[] = [],
    cause?: unknown,
  ) {
    super(`${code}: ${message}`, { cause });
    this.name = 'LocalDiskError';
  }
}

export function assertLocalDiskSpace(directory: string, assets: string[] = [], options: LocalDiskOptions = {}): DiskTarget[] {
  const estimate = options.initialEstimateBytes ?? 0;
  if (!Number.isSafeInteger(estimate) || estimate < 0 || estimate > Number.MAX_SAFE_INTEGER - LOCAL_DISK_MIN_FREE_BYTES) {
    throw new Error('Invalid local disk estimate: use a nonnegative safe byte count');
  }
  const probe = options.probe ?? (path => {
    const disk = statfsSync(path);
    return disk.bavail * disk.bsize;
  });
  const targets: DiskTarget[] = [];
  let inspectedPath = directory;
  try {
    const root = realpathSync(directory);
    for (const path of new Set([root, ...assets.map(asset => realpathSync(asset))])) {
      inspectedPath = path;
      const availableBytes = probe(path);
      if (!Number.isSafeInteger(availableBytes) || availableBytes < 0) throw new Error(`Invalid free-space observation for ${path}`);
      targets.push({ path, availableBytes, requiredBytes: LOCAL_DISK_MIN_FREE_BYTES + (path === root ? estimate : 0) });
    }
    const low = targets.find(target => target.availableBytes < target.requiredBytes);
    if (low) {
      throw new LocalDiskError('LOCAL_DISK_SPACE',
        `${low.path} has ${low.availableBytes} available bytes; ${low.requiredBytes} required at startup. Free space or use another location before retrying.`, targets);
    }
    log.info('startup disk preflight', { directory: root, initialEstimateBytes: estimate, targets });
    return targets;
  } catch (error) {
    const failure = error instanceof LocalDiskError ? error : new LocalDiskError('LOCAL_DISK_CHECK_FAILED',
      `Cannot inspect ${inspectedPath}: ${error instanceof Error ? error.message : String(error)}`, targets, error);
    log.error('startup disk preflight failed', { directory, inspectedPath, initialEstimateBytes: estimate, targets, stack: failure.stack });
    throw failure;
  }
}
