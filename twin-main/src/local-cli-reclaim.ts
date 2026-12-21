// Copyright (c) Microsoft Corporation.
// Licensed under the MIT License.

import { randomUUID } from 'node:crypto';
import { closeSync, lstatSync, mkdirSync, openSync, readFileSync, readdirSync, realpathSync, renameSync, rmSync, unlinkSync, writeFileSync } from 'node:fs';
import { isAbsolute, join, resolve } from 'node:path';
import { setTimeout as sleep } from 'node:timers/promises';
import { z } from 'zod';

const ownerSchema = z.object({
  pid: z.number().int().positive(),
  state: z.enum(['active', 'closed', 'quarantined']),
  reason: z.string().optional(),
}).strict();
const manifestSchema = z.object({
  schemaVersion: z.literal(1), home: z.string(),
  owners: z.record(z.string().uuid(), ownerSchema),
}).strict();
type Manifest = z.infer<typeof manifestSchema>;
const manifestPath = (home: string) => join(home, 'cli-assets.json');
const normalizePath = (p: string) => {
  const abs = resolve(p);
  if (process.platform === 'win32') return abs.toLowerCase();
  if (process.platform === 'darwin' && /^\/private\/(?:var|tmp|etc)(?:\/|$)/.test(abs)) {
    return abs.slice('/private'.length);
  }
  return abs;
};
const samePath = (a: string, b: string) => normalizePath(a) === normalizePath(b);

function directDirectory(path: string): string {
  const canonical = realpathSync(path);
  if (!samePath(path, canonical) || lstatSync(path).isSymbolicLink()) {
    throw new Error(`Linked directory is not a reclamation target: ${path}`);
  }
  if (!lstatSync(path).isDirectory()) throw new Error(`Not a directory: ${path}`);
  return canonical;
}

function readJson(path: string): unknown {
  const entry = lstatSync(path, { throwIfNoEntry: false });
  if (!entry) return undefined;
  if (!entry.isFile() || entry.isSymbolicLink()) throw new Error(`Unknown receipt path: ${path}`);
  return JSON.parse(readFileSync(path, 'utf8'));
}

function readManifest(home: string): Manifest | undefined {
  const raw = readJson(manifestPath(home));
  if (raw === undefined) return undefined;
  const manifest = manifestSchema.parse(raw);
  if (!samePath(manifest.home, home) || !Object.keys(manifest.owners).length) {
    throw new Error(`Unknown CLI resource ownership: ${home}`);
  }
  return manifest;
}

function saveManifest(home: string, manifest: Manifest) {
  const temporary = join(home, `cli-assets.${randomUUID()}.tmp`);
  try {
    writeFileSync(temporary, JSON.stringify(manifest, null, 2), { flag: 'wx' });
    renameSync(temporary, manifestPath(home));
  } finally {
    if (lstatSync(temporary, { throwIfNoEntry: false })) unlinkSync(temporary);
  }
}

async function withAssetLock<T>(home: string, action: () => T): Promise<T> {
  const path = join(home, 'cli-assets.lock'), deadline = Date.now() + 5_000;
  let fd: number;
  for (;;) {
    try { fd = openSync(path, 'wx'); break; }
    catch (error) {
      if ((error as NodeJS.ErrnoException).code !== 'EEXIST') throw error;
      if (Date.now() >= deadline) {
        throw new Error(`CLI asset lock retained at ${path}; confirm its writer exited before reconciling it.`);
      }
      await sleep(25);
    }
  }
  try {
    writeFileSync(fd, JSON.stringify({ pid: process.pid, home }));
    return action();
  }
  finally { closeSync(fd); unlinkSync(path); }
}

export async function registerLocalCliRuntime(home: string): Promise<string> {
  mkdirSync(home, { recursive: true });
  home = directDirectory(home);
  return withAssetLock(home, () => {
    const manifest: Manifest = readManifest(home) ?? { schemaVersion: 1, home, owners: {} };
    const id = randomUUID();
    manifest.owners[id] = { pid: process.pid, state: 'active' };
    saveManifest(home, manifest);
    return id;
  });
}

function assertNoSessionUsers(home: string) {
  const root = join(home, 'session-state');
  if (!lstatSync(root, { throwIfNoEntry: false })) return;
  directDirectory(root);
  for (const session of readdirSync(root, { withFileTypes: true })) {
    if (session.isSymbolicLink()) throw new Error(`Unknown linked session: ${session.name}`);
    if (!session.isDirectory()) continue;
    const directory = join(root, session.name);
    for (const name of readdirSync(directory)) {
      if (!name.startsWith('inuse.')) continue;
      const match = /^inuse\.([1-9]\d*)\.lock$/.exec(name);
      if (!match || !Number.isSafeInteger(Number(match[1]))) throw new Error(`Unknown session lock: ${name}`);
      const pid = Number(match[1]), path = join(directory, name);
      if (lstatSync(path).isSymbolicLink() || readFileSync(path, 'utf8').trim() !== String(pid)) {
        throw new Error(`Unknown session lock contents: ${path}`);
      }
      // A historical closed PID cannot identify the owner of a current lock.
      try { process.kill(pid, 0); }
      catch (error) {
        if ((error as NodeJS.ErrnoException).code === 'ESRCH') continue;
        throw new Error(`Cannot establish session owner exit: ${path}`, { cause: error });
      }
      throw new Error(`CLI assets still have a live session user: ${path}`);
    }
  }
}

function assertPlainTree(directory: string) {
  for (const entry of readdirSync(directory, { withFileTypes: true })) {
    const path = join(directory, entry.name);
    if (entry.isSymbolicLink() || !entry.isFile() && !entry.isDirectory()) {
      throw new Error(`Unknown or linked CLI asset: ${path}`);
    }
    if (entry.isDirectory()) assertPlainTree(path);
  }
}

function reclaimPackage(home: string, apply: boolean) {
  const path = join(home, 'localappdata', 'copilot', 'pkg');
  const entry = lstatSync(path, { throwIfNoEntry: false });
  if (!entry) return { status: 'absent', path };
  directDirectory(join(home, 'localappdata'));
  directDirectory(join(home, 'localappdata', 'copilot'));
  const shared = entry.isSymbolicLink();
  if (!shared) {
    directDirectory(path);
    for (const platform of readdirSync(path, { withFileTypes: true })) {
      if (!/^win32-(x64|arm64)$/.test(platform.name) || !platform.isDirectory() || platform.isSymbolicLink()) {
        throw new Error(`Unknown private CLI package contents: ${join(path, platform.name)}`);
      }
    }
    assertPlainTree(path);
  }
  if (apply) {
    if (shared) unlinkSync(path);
    else rmSync(path, { recursive: true });
  }
  return { status: apply ? 'reclaimed' : 'eligible', path,
    kind: shared ? 'junction-only; shared target retained' : 'private-cli-package' };
}

export async function retireLocalCliRuntime(home: string, id: string, reason?: string) {
  home = directDirectory(home);
  return withAssetLock(home, () => {
    const manifest = readManifest(home), owner = manifest?.owners[id];
    if (!manifest || !owner || owner.pid !== process.pid || owner.state !== 'active') {
      throw new Error(`Unknown CLI runtime retirement: ${home}, ${id}`);
    }
    owner.state = reason ? 'quarantined' : 'closed';
    if (reason) owner.reason = reason;
    saveManifest(home, manifest);
    const pending = Object.values(manifest.owners).filter(owner => owner.state !== 'closed');
    if (pending.length) {
      return { status: 'retained', home, pending };
    }
    try {
      assertNoSessionUsers(home);
      return reclaimPackage(home, true);
    } catch (error) {
      owner.state = 'quarantined';
      owner.reason = `Asset cleanup failed: ${error instanceof Error ? error.message : String(error)}`;
      saveManifest(home, manifest);
      throw error;
    }
  });
}

function legacyExitConfirmed(run: string, home: string): boolean {
  const paths = z.object({ home: z.string(), workspace: z.string() });
  const native = paths.extend({
    mode: z.literal('copilot-native'), cleanupComplete: z.literal(true), sessionId: z.string().uuid(),
  }).safeParse(readJson(join(run, 'result.json')));
  const local = paths.extend({
    schemaVersion: z.literal(1), mode: z.literal('local-eval'), status: z.literal('closed'), runId: z.string().uuid(),
  }).safeParse(readJson(join(run, 'cleanup.json')));
  const judge = z.object({ status: z.literal('completed'), sessionId: z.string().uuid() })
    .safeParse(readJson(join(run, 'response.json')));
  const policy = paths.extend({ sessionId: z.string().uuid() })
    .safeParse(readJson(join(run, 'session-policy.json')));
  const proof = native.success ? native.data : local.success ? local.data
    : judge.success && policy.success && judge.data.sessionId === policy.data.sessionId ? policy.data : undefined;
  return !!proof && samePath(proof.home, home) && samePath(proof.workspace, join(run, 'workspace'));
}

/** Explicit retired-run cleanup; never scans a parent or changes execution evidence. */
export async function reclaimLocalCliAssets(run: string, apply = false) {
  if (!isAbsolute(run)) throw new Error('Select one absolute local evaluation run directory.');
  run = directDirectory(run);
  const home = directDirectory(join(run, 'copilot'));
  return withAssetLock(home, () => {
    const manifest = readManifest(home);
    if (manifest) {
      if (Object.values(manifest.owners).some(owner => owner.state !== 'closed')) {
        throw new Error(`Active or quarantined CLI resources retained: ${home}`);
      }
    } else if (!legacyExitConfirmed(run, home)) {
      throw new Error(`No confirmed clean exit/ownership receipt; retain ${home} and request owner confirmation.`);
    }
    assertNoSessionUsers(home);
    return reclaimPackage(home, apply);
  });
}
