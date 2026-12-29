// Copyright (c) Microsoft Corporation.
// Licensed under the MIT License.

import { spawnSync } from 'node:child_process';
import { closeSync, existsSync, openSync, realpathSync, unlinkSync, writeFileSync } from 'node:fs';
import { delimiter, dirname, join, resolve } from 'node:path';
import { fileURLToPath } from 'node:url';
import { getLogger } from './log.js';
import { npmRegistryArgs } from './npm-registry.js';

const log = getLogger('native-sqlite');
const probe = 'const db = new (require("better-sqlite3"))(":memory:"); db.prepare("SELECT 1").get(); db.close();';

function probeSqlite(pkgRoot: string): string | null {
  // Keep failed bindings out of this process, and release the DLL before repair.
  const result = spawnSync(process.execPath, ['--input-type=commonjs', '-e', probe], {
    cwd: pkgRoot, encoding: 'utf8', windowsHide: true, timeout: 30_000,
  });
  if (result.error) throw result.error;
  if (result.status === 0) return null;
  return result.stderr.trim() || `SQLite probe exited ${result.status} (signal ${result.signal}).`;
}

export function findNpmCli(): string {
  const nodeDir = dirname(process.execPath);
  const candidates = [
    process.env.npm_execpath,
    join(nodeDir, 'node_modules', 'npm', 'bin', 'npm-cli.js'),
    join(nodeDir, '..', 'lib', 'node_modules', 'npm', 'bin', 'npm-cli.js'),
  ];
  for (const dir of (process.env.PATH ?? '').split(delimiter)) {
    if (!dir) continue;
    candidates.push(join(dir, 'node_modules', 'npm', 'bin', 'npm-cli.js'));
    const executable = join(dir, 'npm');
    if (existsSync(executable)) candidates.push(realpathSync(executable));
  }
  const cli = candidates.find(p => p && p.endsWith('npm-cli.js') && existsSync(p));
  if (!cli) throw new Error('npm is missing. Install npm for this Node.js installation, then retry.');
  return cli;
}

/** Startup repairs only ABI mismatches; installation also replaces foreign-platform bindings. */
export function ensureSqlite(pkgRoot: string, mode: 'startup' | 'install' = 'startup'): void {
  const context = { pkgRoot, node: process.version, nodeAbi: process.versions.modules, mode };
  if (Number(process.versions.node.split('.')[0]) < 24) {
    throw new Error(`Node.js 24+ is required (found ${process.version}); Node 26 LTS is recommended.`);
  }
  const initialError = probeSqlite(pkgRoot);
  if (!initialError) return;
  log.warn('native SQLite probe failed', { ...context, err: initialError });
  const recovery = `npm --prefix "${pkgRoot}" rebuild better-sqlite3`;
  if (mode === 'startup' && !/NODE_MODULE_VERSION\s+\d+/.test(initialError)) {
    throw new Error(`SQLite failed to load; not an ABI mismatch, so no automatic rebuild was attempted. ${initialError}`);
  }
  const registryArgs = npmRegistryArgs(process.env, { cwd: pkgRoot });

  // This is shared by every bot using this code bundle, not a per-bot lock.
  const lockPath = join(pkgRoot, '.twin-sqlite-repair.lock');
  let fd: number;
  try {
    fd = openSync(lockPath, 'wx');
  } catch (err) {
    if ((err as NodeJS.ErrnoException).code !== 'EEXIST') throw err;
    throw new Error(
      `A SQLite repair lock exists at "${lockPath}". Wait for that repair to finish and retry. ` +
      'If it was interrupted, confirm its npm/build processes have exited before removing the lock.',
    );
  }
  let releaseLock = true;
  try {
    writeFileSync(fd, JSON.stringify({ pid: process.pid, node: process.execPath, startedAt: new Date().toISOString() }));
    // A different starter may have completed the repair before we acquired the lock.
    if (!probeSqlite(pkgRoot)) return;
    const npmCli = findNpmCli();
    log.info('rebuilding native SQLite once; bot data is unchanged', context);
    const result = spawnSync(process.execPath, [
      npmCli, 'rebuild', 'better-sqlite3', '--foreground-scripts', '--no-audit', '--no-fund',
      ...registryArgs,
    ], {
      cwd: pkgRoot, stdio: 'inherit', windowsHide: true, timeout: 180_000,
      env: { ...process.env, PATH: `${dirname(process.execPath)}${delimiter}${process.env.PATH ?? ''}` },
    });
    if (result.error) {
      // A timed-out npm may leave a compiler child. Do not let another repair race it.
      releaseLock = (result.error as NodeJS.ErrnoException).code !== 'ETIMEDOUT';
      throw result.error;
    }
    if (result.status !== 0) {
      throw new Error(`npm rebuild exited ${result.status} (signal ${result.signal}); see npm output above.`);
    }
    const remainingError = probeSqlite(pkgRoot);
    if (remainingError) throw new Error(`SQLite still fails after npm rebuild: ${remainingError}`);
    log.info('native SQLite repair verified', context);
  } catch (err) {
    log.error('native SQLite repair failed', { ...context, err: err instanceof Error ? err.stack : String(err), recovery });
    throw new Error(
      `Automatic SQLite repair failed: ${err instanceof Error ? err.message : String(err)} ` +
      `Stop other Twin instances using this bundle if its binary is in use, then run: ${recovery}. ` +
      'Check network access and npm output; a missing prebuilt may require C++ build tools. ' +
      (!releaseLock ? `After all build processes have exited, remove "${lockPath}" before retrying.` : ''),
      { cause: err },
    );
  } finally {
    closeSync(fd);
    if (releaseLock) unlinkSync(lockPath);
  }
}

// The installers invoke this directly, without loading the service or any bot data.
if (process.argv[1] && resolve(process.argv[1]) === fileURLToPath(import.meta.url)) {
  try {
    ensureSqlite(resolve(dirname(fileURLToPath(import.meta.url)), '..'), 'install');
  } catch (err) {
    log.error('native dependency check failed', { err: err instanceof Error ? err.stack : String(err) });
    process.exitCode = 1;
  }
}
