// Copyright (c) Microsoft Corporation.
// Licensed under the MIT License.

import { execFile } from 'node:child_process';
import { createHash } from 'node:crypto';
import { existsSync, mkdirSync, readFileSync, rmSync, writeFileSync } from 'node:fs';
import { join } from 'node:path';
import { fileURLToPath } from 'node:url';
import { promisify } from 'node:util';
import { findNpmCli } from '../native-sqlite.js';
import {
  NPM_REGISTRY_ENV,
  npmRegistryArgs,
  preflightNpmRegistry,
  resolveEffectiveNpmRegistryForPackage,
} from '../npm-registry.js';
import { extractNpmErrorSummary } from './sdk-manager.js';

const WORKIQ_PACKAGE = '@microsoft/workiq';
const bundle = fileURLToPath(new URL('../../config/workiq-mcp/', import.meta.url));
const installs = new Map<string, Promise<void>>();

export function workiqEntry(dir: string): string {
  return join(dir, 'node_modules', '@microsoft', 'workiq', 'bin', 'workiq.js');
}

// The bot owns its data directory, but several conversations can start together.
export function ensureWorkiq(dir: string): Promise<void> {
  const pending = installs.get(dir);
  if (pending) return pending;
  const install = installWorkiq(dir).finally(() => installs.delete(dir));
  installs.set(dir, install);
  return install;
}

async function installWorkiq(dir: string): Promise<void> {
  const manifest = readFileSync(join(bundle, 'package.json'));
  const lock = readFileSync(join(bundle, 'package-lock.json'));
  const pkg = JSON.parse(lock.toString()).packages?.['node_modules/@microsoft/workiq'];
  if (!/^sha512-[A-Za-z0-9+/]{86}==$/.test(pkg?.integrity)
    || pkg.version !== JSON.parse(manifest.toString()).dependencies['@microsoft/workiq']) {
    throw new Error('WorkIQ requires an exact version and SHA-512 integrity in its lockfile.');
  }
  const hash = createHash('sha256').update(manifest).update(lock).digest('hex');
  const marker = join(dir, '.installed');
  const localManifest = join(dir, 'package.json');
  const localLock = join(dir, 'package-lock.json');
  if (existsSync(marker) && readFileSync(marker, 'utf8') === hash && existsSync(workiqEntry(dir))
    && existsSync(localManifest) && manifest.equals(readFileSync(localManifest))
    && existsSync(localLock) && lock.equals(readFileSync(localLock))) return;

  mkdirSync(dir, { recursive: true });
  rmSync(marker, { force: true });
  writeFileSync(localManifest, manifest);
  writeFileSync(localLock, lock);
  const registryArgs = npmRegistryArgs(process.env, { cwd: dir });
  const target = resolveEffectiveNpmRegistryForPackage(WORKIQ_PACKAGE, process.env, { cwd: dir });
  const preflight = await preflightNpmRegistry(target.registry, { skip: target.skipPreflight });
  if (!preflight.ok) {
    throw new Error(
      `WorkIQ npm ci failed: ${preflight.message}. Set ${NPM_REGISTRY_ENV} to an approved npm registry/proxy or configure ~/.npmrc.`,
    );
  }
  const args = [findNpmCli(), 'ci', '--ignore-scripts', '--no-audit', '--no-fund', ...registryArgs];
  try {
    // Leave room for the normal session to open within the worker's 60s deadline.
    await promisify(execFile)(process.execPath, args, { cwd: dir, windowsHide: true, timeout: 40_000 });
  } catch (cause) {
    const stderr = typeof (cause as { stderr?: unknown })?.stderr === 'string'
      ? extractNpmErrorSummary((cause as { stderr: string }).stderr)
      : '';
    const detail = stderr ? ` ${stderr}` : '';
    throw new Error(`WorkIQ npm ci failed.${detail} Check registry access (${NPM_REGISTRY_ENV} or ~/.npmrc) and package integrity.`, { cause });
  }
  if (!existsSync(workiqEntry(dir))) throw new Error('WorkIQ executable missing after npm ci.');
  writeFileSync(marker, hash);
}
