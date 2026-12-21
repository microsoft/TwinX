// Copyright (c) Microsoft Corporation.
// Licensed under the MIT License.

// Offline local-zip upgrade for source-only TwinX deployments.
//
// Accepts ONLY a local `.zip` file produced by `npm run pack:client` (never a
// remote URL), validates integrity and zip-slip safety, extracts into a
// version-isolated directory (`<installRoot>/twin-main-<version>`), installs
// production dependencies when needed, updates the local `twin` shim, and
// delegates idle-aware restart to the newly installed entrypoint.

import { execFileSync, spawnSync } from 'node:child_process';
import { createHash } from 'node:crypto';
import {
  chmodSync,
  existsSync,
  mkdirSync,
  readFileSync,
  renameSync,
  rmSync,
  statSync,
  writeFileSync,
} from 'node:fs';
import { homedir } from 'node:os';
import { basename, dirname, isAbsolute, join, normalize, resolve, sep } from 'node:path';
import JSZip from 'jszip';

export const PACKAGE_METADATA_FILE = '.twinx-package.json';
const SEMVER_RE = /^(0|[1-9]\d*)\.(0|[1-9]\d*)\.(0|[1-9]\d*)(?:-([0-9A-Za-z.-]+))?$/;
const SHA256_RE = /^[0-9a-f]{64}$/i;
const URL_SCHEME_RE = /^[a-z][a-z0-9+.-]*:\/\//i;
const DRIVE_PREFIX_RE = /^[a-z]:/i;
const CONTROL_CHAR_RE = /[\0\r\n]/;
const SHELL_META_RE = /[&|<>^"`$\0\r\n]/;
const UNIX_SYMLINK_MODE = 0o120000;
const UNIX_FILE_TYPE_MASK = 0o170000;

export interface ClientPackageMetadata {
  format: 'twinx-client-zip/v1';
  name: 'twin-main';
  version: string;
  includesNodeModules: boolean;
  platform: string;
  arch: string;
  nodeVersion: string;
  nodeAbi: string;
  builtAt: string;
}

export interface LocalUpgradeOptions {
  from: string;
  sha256?: string;
  installRoot?: string;
  dataRoot?: string;
  currentVersion: string;
  force?: boolean;
  allowDowngrade?: boolean;
  restart?: boolean;
  ifIdle?: boolean;
  registry?: string;
  platform?: NodeJS.Platform;
  arch?: string;
  nodeAbi?: string;
  execPath?: string;
  runNpmInstall?: (targetDir: string, registry: string) => void;
  runRestart?: (entryScript: string, opts: { dataRoot: string; ifIdle: boolean }) => number;
  log?: (msg: string) => void;
}

export interface LocalUpgradeResult {
  version: string;
  previousVersion: string;
  sha256: string;
  installDir: string;
  reusedNodeModules: boolean;
  shimPath: string | null;
  restartStatus: 'skipped-flag' | 'restarted' | 'busy';
}

function comparePrerelease(a: string | undefined, b: string | undefined): -1 | 0 | 1 {
  if (!a && !b) return 0;
  if (!a) return 1; // release > prerelease
  if (!b) return -1;
  const pa = a.split('.');
  const pb = b.split('.');
  const len = Math.max(pa.length, pb.length);
  for (let i = 0; i < len; i++) {
    if (i >= pa.length) return -1;
    if (i >= pb.length) return 1;
    const ia = pa[i];
    const ib = pb[i];
    if (ia === ib) continue;
    const numA = /^\d+$/.test(ia);
    const numB = /^\d+$/.test(ib);
    if (numA && numB) return BigInt(ia) > BigInt(ib) ? 1 : -1;
    if (numA) return -1;
    if (numB) return 1;
    return ia > ib ? 1 : -1;
  }
  return 0;
}

/** SemVer 2.0 comparison (including prerelease identifiers); returns null if either is invalid. */
export function compareSemver(a: string, b: string): -1 | 0 | 1 | null {
  const ma = SEMVER_RE.exec(a.trim());
  const mb = SEMVER_RE.exec(b.trim());
  if (!ma || !mb) return null;
  for (let i = 1; i <= 3; i++) {
    const na = BigInt(ma[i]);
    const nb = BigInt(mb[i]);
    if (na !== nb) return na > nb ? 1 : -1;
  }
  return comparePrerelease(ma[4], mb[4]);
}

/** Strictly validate an npm registry URL (http/https only, no shell metacharacters). */
export function validateRegistryUrl(raw: string): string {
  const trimmed = raw.trim();
  if (!trimmed || SHELL_META_RE.test(trimmed)) {
    throw new Error(`Invalid npm registry URL: ${JSON.stringify(raw)}`);
  }
  let parsed: URL;
  try {
    parsed = new URL(trimmed);
  } catch {
    throw new Error(`Invalid npm registry URL: ${raw}`);
  }
  if (parsed.protocol !== 'https:' && parsed.protocol !== 'http:') {
    throw new Error(`Unsupported npm registry protocol (${parsed.protocol}); expected http: or https:.`);
  }
  return parsed.toString();
}

/** Reject URLs and verify the source path points to an existing local file. */
export function validateLocalZipPath(from: string): string {
  const trimmed = from.trim();
  if (!trimmed) throw new Error('Missing --from <path-to-zip> argument.');
  if (URL_SCHEME_RE.test(trimmed)) {
    throw new Error('Remote URLs are not allowed for local upgrade. Download the .zip file locally first and pass its file path to --from.');
  }
  const abs = resolve(trimmed);
  if (!existsSync(abs)) {
    throw new Error(`Upgrade zip not found: ${abs}`);
  }
  const st = statSync(abs);
  if (!st.isFile()) {
    throw new Error(`Upgrade source is not a file: ${abs}`);
  }
  return abs;
}

/** Validate a single archive entry path against traversal, absolute paths, and drive prefixes. */
export function sanitizeArchiveEntryPath(rawName: string, stageDir: string): string {
  if (!rawName || rawName.includes('\0')) {
    throw new Error(`Unsafe zip entry path: ${JSON.stringify(rawName)}`);
  }
  const slashNormalized = rawName.replaceAll('\\', '/');
  if (slashNormalized.startsWith('/') || DRIVE_PREFIX_RE.test(slashNormalized)) {
    throw new Error(`Archive entry must be relative: ${rawName}`);
  }
  const segments = slashNormalized.split('/').filter(Boolean);
  if (segments.some((s) => s === '..')) {
    throw new Error(`Archive entry attempts directory traversal: ${rawName}`);
  }
  const rel = normalize(segments.join(sep));
  if (!rel || rel === '.' || isAbsolute(rel)) {
    throw new Error(`Invalid archive entry path: ${rawName}`);
  }
  const resolvedStage = resolve(stageDir);
  const destination = resolve(resolvedStage, rel);
  const prefix = resolvedStage.endsWith(sep) ? resolvedStage : `${resolvedStage}${sep}`;
  if (!destination.startsWith(prefix)) {
    throw new Error(`Archive entry escapes staging directory: ${rawName}`);
  }
  return destination;
}

function isSymlinkEntry(entry: JSZip.JSZipObject): boolean {
  const unixPerms = typeof entry.unixPermissions === 'number' ? entry.unixPermissions : 0;
  return (unixPerms & UNIX_FILE_TYPE_MASK) === UNIX_SYMLINK_MODE;
}

function resolveNpmCliInvocation(
  args: string[],
  platform: NodeJS.Platform = process.platform,
  nodeExecPath: string = process.execPath,
  env: NodeJS.ProcessEnv = process.env,
): { file: string; args: string[] } {
  if (platform !== 'win32') {
    return { file: 'npm', args };
  }
  const bundledNpmCli = join(dirname(nodeExecPath), 'node_modules', 'npm', 'bin', 'npm-cli.js');
  if (existsSync(bundledNpmCli) && statSync(bundledNpmCli).isFile()) {
    return { file: nodeExecPath, args: [bundledNpmCli, ...args] };
  }
  const npmExecPath = env.npm_execpath;
  if (
    npmExecPath &&
    basename(npmExecPath).toLowerCase() === 'npm-cli.js' &&
    existsSync(npmExecPath) &&
    statSync(npmExecPath).isFile()
  ) {
    return { file: nodeExecPath, args: [npmExecPath, ...args] };
  }
  throw new Error('Could not locate npm-cli.js alongside Node.js. Ensure npm is installed with Node.js 24+.');
}

function defaultRunNpmInstall(targetDir: string, registry: string): void {
  const safeRegistry = validateRegistryUrl(registry);
  const inv = resolveNpmCliInvocation(['ci', '--omit=dev', `--registry=${safeRegistry}`, '--no-audit', '--no-fund']);
  const res = spawnSync(inv.file, inv.args, {
    cwd: targetDir,
    stdio: 'inherit',
    shell: false,
    windowsHide: true,
  });
  if (res.error) throw res.error;
  if (res.status !== 0) {
    throw new Error(`npm ci --omit=dev failed with exit code ${res.status ?? 'unknown'}.`);
  }
}

function defaultRunRestart(
  entryScript: string,
  opts: { dataRoot: string; ifIdle: boolean },
  execPath: string,
): number {
  const args = [entryScript, 'restart', '--all', '--data-root', opts.dataRoot];
  if (opts.ifIdle) args.push('--if-idle');
  try {
    execFileSync(execPath, args, { stdio: 'inherit' });
    return 0;
  } catch (err) {
    const status = (err as { status?: number }).status;
    if (typeof status === 'number') return status;
    throw err;
  }
}

function assertSafeShimPath(label: string, value: string, platform: NodeJS.Platform): void {
  if (!value || CONTROL_CHAR_RE.test(value)) {
    throw new Error(`Unsafe control character in ${label} path.`);
  }
  if (platform === 'win32' && value.includes('"')) {
    throw new Error(`Double quote is not allowed in Windows ${label} path.`);
  }
}

/** Write/update the `~/.twin/bin/twin(.cmd)` shim pointing at the installed version. */
export function writeTwinShim(
  installRoot: string,
  entryScript: string,
  opts: { dataRoot?: string; platform?: NodeJS.Platform; execPath?: string } = {},
): string {
  const platform = opts.platform ?? process.platform;
  const execPath = opts.execPath ?? process.execPath;
  const dataRoot = opts.dataRoot ?? join(installRoot, 'data');

  assertSafeShimPath('dataRoot', dataRoot, platform);
  assertSafeShimPath('execPath', execPath, platform);
  assertSafeShimPath('entryScript', entryScript, platform);

  const binDir = join(installRoot, 'bin');
  mkdirSync(binDir, { recursive: true });

  if (platform === 'win32') {
    const shimPath = join(binDir, 'twin.cmd');
    const escCmd = (s: string) => s.replaceAll('%', '%%');
    const body = [
      '@echo off',
      'setlocal',
      `if not defined TWIN_DATA_ROOT set "TWIN_DATA_ROOT=${escCmd(dataRoot)}"`,
      `"${escCmd(execPath)}" "${escCmd(entryScript)}" %*`,
      '',
    ].join('\r\n');
    writeFileSync(shimPath, body, 'utf8');
    return shimPath;
  }

  const shimPath = join(binDir, 'twin');
  const escSh = (s: string) => s.replaceAll("'", "'\\''");
  const body = [
    '#!/usr/bin/env sh',
    'if [ -z "${TWIN_DATA_ROOT:-}" ]; then',
    `  TWIN_DATA_ROOT='${escSh(dataRoot)}'`,
    'fi',
    'export TWIN_DATA_ROOT',
    `exec '${escSh(execPath)}' '${escSh(entryScript)}' "$@"`,
    '',
  ].join('\n');
  writeFileSync(shimPath, body, 'utf8');
  chmodSync(shimPath, 0o755);
  return shimPath;
}

/**
 * Upgrade `twin-main` from a local `.zip` package into a version-isolated
 * directory under `<installRoot>/twin-main-<version>`.
 */
export async function upgradeFromLocalZip(opts: LocalUpgradeOptions): Promise<LocalUpgradeResult> {
  const log = opts.log ?? console.log;
  const platform = opts.platform ?? process.platform;
  const arch = opts.arch ?? process.arch;
  const nodeAbi = opts.nodeAbi ?? process.versions.modules;
  const execPath = opts.execPath ?? process.execPath;
  const installRoot = resolve(opts.installRoot ?? join(homedir(), '.twin'));
  const effectiveDataRoot = resolve(
    opts.dataRoot ?? (process.env.TWIN_DATA_ROOT?.trim() || join(installRoot, 'data')),
  );
  const registry = validateRegistryUrl(opts.registry ?? process.env.TWIN_NPM_REGISTRY ?? 'https://registry.npmjs.org/');

  const zipPath = validateLocalZipPath(opts.from);
  const zipBytes = readFileSync(zipPath);
  const actualSha256 = createHash('sha256').update(zipBytes).digest('hex');

  if (opts.sha256 !== undefined) {
    const expected = opts.sha256.trim().toLowerCase();
    if (!SHA256_RE.test(expected)) {
      throw new Error('Invalid --sha256 value: expected a 64-character hexadecimal SHA-256 digest.');
    }
    if (actualSha256 !== expected) {
      throw new Error(`SHA-256 mismatch for ${zipPath}: expected ${expected}, got ${actualSha256}.`);
    }
  }

  const archive = await JSZip.loadAsync(zipBytes);
  const pkgEntry = archive.file('package.json');
  if (!pkgEntry) {
    throw new Error('Invalid client zip: missing package.json at archive root.');
  }
  const distEntry = archive.file('dist/index.js');
  if (!distEntry) {
    throw new Error('Invalid client zip: missing dist/index.js.');
  }

  const pkgJson = JSON.parse(await pkgEntry.async('string')) as { name?: unknown; version?: unknown };
  if (pkgJson.name !== 'twin-main' || typeof pkgJson.version !== 'string' || !SEMVER_RE.test(pkgJson.version)) {
    throw new Error(`Invalid twin-main package.json in archive (name=${String(pkgJson.name)}, version=${String(pkgJson.version)}).`);
  }
  const targetVersion = pkgJson.version;

  const cmp = compareSemver(targetVersion, opts.currentVersion);
  if (cmp === null) {
    throw new Error(`Cannot compare versions: current=${opts.currentVersion}, target=${targetVersion}.`);
  }
  if (cmp < 0 && !opts.allowDowngrade) {
    throw new Error(
      `Refusing to downgrade from v${opts.currentVersion} to v${targetVersion}. Pass --allow-downgrade to install an older version.`,
    );
  }
  if (cmp === 0 && !opts.force) {
    throw new Error(
      `Already running v${targetVersion}. Pass --force to reinstall the same version.`,
    );
  }

  let metadata: Partial<ClientPackageMetadata> | null = null;
  const metaEntry = archive.file(PACKAGE_METADATA_FILE);
  if (metaEntry) {
    try {
      metadata = JSON.parse(await metaEntry.async('string')) as Partial<ClientPackageMetadata>;
    } catch {
      throw new Error(`Corrupt ${PACKAGE_METADATA_FILE} in archive.`);
    }
  }

  mkdirSync(installRoot, { recursive: true });
  const stageDir = join(installRoot, `.staging-twin-main-${targetVersion}-${process.pid}-${Date.now()}`);
  const targetDir = join(installRoot, `twin-main-${targetVersion}`);
  let backupDir: string | null = null;

  let reusedNodeModules = false;
  try {
    mkdirSync(stageDir, { recursive: true });
    for (const [entryName, entry] of Object.entries(archive.files)) {
      if (isSymlinkEntry(entry)) {
        throw new Error(`Refusing to extract symlink entry from archive: ${entryName}`);
      }
      if (entry.dir) {
        const dirPath = sanitizeArchiveEntryPath(entryName, stageDir);
        mkdirSync(dirPath, { recursive: true });
        continue;
      }
      const destPath = sanitizeArchiveEntryPath(entryName, stageDir);
      mkdirSync(dirname(destPath), { recursive: true });
      const content = await entry.async('nodebuffer');
      writeFileSync(destPath, content);
      if (platform !== 'win32' && typeof entry.unixPermissions === 'number' && (entry.unixPermissions & 0o111) !== 0) {
        chmodSync(destPath, entry.unixPermissions & 0o777);
      }
    }

    reusedNodeModules =
      metadata?.includesNodeModules === true &&
      metadata.platform === platform &&
      metadata.arch === arch &&
      metadata.nodeAbi === nodeAbi &&
      existsSync(join(stageDir, 'node_modules'));

    if (reusedNodeModules) {
      log(`Reusing prebuilt node_modules (${platform}/${arch}, Node ABI ${nodeAbi}).`);
    } else {
      const stagedNodeModules = join(stageDir, 'node_modules');
      if (existsSync(stagedNodeModules)) {
        rmSync(stagedNodeModules, { recursive: true, force: true });
      }
      log(`Installing production dependencies into ${stageDir}...`);
      const installFn = opts.runNpmInstall ?? defaultRunNpmInstall;
      installFn(stageDir, registry);
    }

    writeFileSync(join(stageDir, '.bundle-sha256'), `${actualSha256}\n`, 'utf8');
    writeFileSync(join(stageDir, '.bundle-node-abi'), `${nodeAbi}\n`, 'utf8');

    if (existsSync(targetDir)) {
      if (!opts.force) {
        throw new Error(`Target directory already exists: ${targetDir}. Pass --force to replace it.`);
      }
      backupDir = join(installRoot, `.backup-twin-main-${targetVersion}-${process.pid}-${Date.now()}`);
      renameSync(targetDir, backupDir);
    }

    renameSync(stageDir, targetDir);
    if (backupDir && existsSync(backupDir)) {
      rmSync(backupDir, { recursive: true, force: true });
      backupDir = null;
    }
  } catch (err) {
    if (existsSync(stageDir)) {
      rmSync(stageDir, { recursive: true, force: true });
    }
    if (backupDir && existsSync(backupDir) && !existsSync(targetDir)) {
      try {
        renameSync(backupDir, targetDir);
      } catch {
        /* best-effort restore */
      }
    }
    throw err;
  }

  const entryScript = join(targetDir, 'dist', 'index.js');
  const shimPath = writeTwinShim(installRoot, entryScript, {
    dataRoot: effectiveDataRoot,
    platform,
    execPath,
  });

  log(`Installed twin-main v${targetVersion} → ${targetDir}`);
  log(`SHA-256: ${actualSha256}`);
  log(`Shim updated: ${shimPath}`);

  if (opts.restart === false) {
    return {
      version: targetVersion,
      previousVersion: opts.currentVersion,
      sha256: actualSha256,
      installDir: targetDir,
      reusedNodeModules,
      shimPath,
      restartStatus: 'skipped-flag',
    };
  }

  const ifIdle = opts.ifIdle !== false;
  const restartFn = opts.runRestart ?? ((script, rOpts) => defaultRunRestart(script, rOpts, execPath));
  const exitCode = restartFn(entryScript, { dataRoot: effectiveDataRoot, ifIdle });

  let restartStatus: LocalUpgradeResult['restartStatus'];
  if (exitCode === 0) {
    restartStatus = 'restarted';
  } else if (exitCode === 3) {
    restartStatus = 'busy';
    log(`v${targetVersion} is installed, but an active conversation turn is in flight.`);
    log(`When idle, run: node "${entryScript}" restart --all --data-root "${effectiveDataRoot}"`);
  } else {
    throw new Error(`New version v${targetVersion} was installed at ${targetDir}, but restart exited with code ${exitCode}.`);
  }

  return {
    version: targetVersion,
    previousVersion: opts.currentVersion,
    sha256: actualSha256,
    installDir: targetDir,
    reusedNodeModules,
    shimPath,
    restartStatus,
  };
}
