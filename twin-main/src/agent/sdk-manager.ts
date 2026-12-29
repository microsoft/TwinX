// Copyright (c) Microsoft Corporation.
// Licensed under the MIT License.

// Optional-dependency manager for the heavy `@github/copilot` CLI.
//
// The `@github/copilot` CLI is ~265 MB (tree-sitter wasms, ripgrep, platform
// binaries). `@microsoft/copilot-sdk` (~0.6 MB) is imported at module load.
// Twin passes the installed platform binary's path to the SDK so its runtime
// matches the package pin rather than downloading another copy. Both the loader
// and matching platform binary must be present.
//
// This module installs or hydrates the CLI at boot via `ensureCopilotCli()`.
//
// Dev path is unaffected: `@github/copilot` stays in `package.json`
// `dependencies`, so `npm install` in the repo installs it as before. The
// bundle builder moves it to a `twinOptionalDeps` field so `npm install
// --omit=dev` in staging never downloads the 265 MB CLI; this module reads the
// pinned version from EITHER location.

import { existsSync, readFileSync, readdirSync, realpathSync, mkdirSync, rmSync, copyFileSync } from 'node:fs';
import { cp as fspCp } from 'node:fs/promises';
import { basename, dirname, join } from 'node:path';
import { fileURLToPath, pathToFileURL } from 'node:url';
import { createRequire } from 'node:module';
import { spawn } from 'node:child_process';
import { getLogger } from '../log.js';
import {
  isNpmConnectivityError,
  NPM_REGISTRY_ENV,
  npmRegistryArgs,
  preflightNpmRegistry,
  resolveEffectiveNpmRegistryForPackage,
} from '../npm-registry.js';
import { redactDiagnosticText } from '../diagnostic-redaction.js';

const slog = getLogger('sdk-manager');

const CLI_PACKAGE = '@github/copilot';
/** Fallback pin if neither package.json field carries a version. Keep in lockstep
 *  with the `@github/copilot` pin in package.json and the `@microsoft/copilot-sdk` it
 *  pairs with — a version-less manifest must still target an SDK-compatible CLI
 *  (the SDK resolves the CLI at runtime and only supports a matching layout). */
const CLI_VERSION_FALLBACK = '1.0.125';

/** Structured record of the most recent failed CLI install (issue #42). Kept in
 *  module state so the Settings readiness check can surface a copy-pasteable
 *  recovery command + the FULL package spec the user needs (the runtime log
 *  truncates the npm error). Reset to null on a successful install. */
export interface InstallFailure {
  /** The full `@github/copilot@<version>` spec that failed (never truncated). */
  spec: string;
  /** npm's machine-readable error code, e.g. `ETARGET`, `E404`, `E401`, `ERR_SSL_*`. Null if unknown. */
  npmCode: string | null;
  /** Failure category used for remediation hints across CLI, readiness, and backoff messages. */
  kind?: 'auth' | 'connectivity' | 'other';
  /** Up to 300 chars of redacted npm error summary — enough to identify the cause. */
  stderr: string;
  /** The package root the install targets — where the user runs the recovery. */
  pkgRoot: string;
  /** ISO timestamp of the failure. */
  at: string;
}

let lastInstallError: InstallFailure | null = null;

/** Timestamp (ms) of the last network install ATTEMPT, so a persistently offline
 *  machine doesn't spawn `npm install` on every single turn (`requireCopilotCli`
 *  is the per-turn last-resort path). Paired with `lastInstallError` as a simple
 *  backoff memo — see `installCopilotCli`. */
let lastInstallAttemptAt = 0;
/** Minimum gap between failed network install attempts within a process. */
const INSTALL_RETRY_BACKOFF_MS = 5 * 60_000;

/** The most recent failed CLI install, or null if the last attempt succeeded
 *  (or none ran yet). Read by the readiness check to surface recovery steps. */
export function getLastInstallError(): InstallFailure | null {
  return lastInstallError;
}

/** Build the copy-pasteable recovery command shown in logs + the Settings UI. */
export function copilotRecoveryCommand(pkgRoot = findPackageRoot()): string {
  return `node "${join(pkgRoot, 'dist', 'index.js')}" install-cli`;
}

/** Wrap text in a CommonMark-safe inline code span so Teams Markdown preserves
 *  Windows paths like `\.twin` verbatim instead of treating `\.` as an escape. */
function formatInlineCode(text: string): string {
  const runs = text.match(/`+/g);
  const fence = '`'.repeat((runs ? Math.max(...runs.map((r) => r.length)) : 0) + 1);
  const needsPad =
    text.startsWith('`') ||
    text.endsWith('`') ||
    (text.startsWith(' ') && text.endsWith(' ') && text.trim().length > 0);
  return needsPad ? `${fence} ${text} ${fence}` : `${fence}${text}${fence}`;
}

function extractNpmErrorCode(text: string): string | null {
  const explicit = /npm\s+(?:error|ERR!)\s+code\s+([A-Za-z0-9_/-]+)/i.exec(text)?.[1];
  if (explicit) return explicit;
  if (/\b401\s+Unauthorized\b/i.test(text)) return 'E401';
  const sslCode = /\b(ERR_SSL_[A-Z0-9_/-]+)\b/.exec(text)?.[1];
  if (sslCode) return sslCode;
  const netCode = /\b(EPROTO|UNABLE_TO_VERIFY_LEAF_SIGNATURE|SELF_SIGNED_CERT_IN_CHAIN|DEPTH_ZERO_SELF_SIGNED_CERT|CERT_[A-Z0-9_]+|ENOTFOUND|EAI_AGAIN|ECONNREFUSED|ECONNRESET|EHOSTUNREACH|ENETUNREACH|ETIMEDOUT)\b/.exec(text)?.[1];
  if (netCode) return netCode;
  return null;
}

function isNpmAuthError(npmCode: string | null, text: string): boolean {
  if (npmCode?.toUpperCase() === 'E401') return true;
  return /\b(?:npm\s+(?:error|ERR!)\s+code\s+E401|401\s+Unauthorized)\b/i.test(text);
}

function classifyInstallFailure(npmCode: string | null, text: string): 'auth' | 'connectivity' | 'other' {
  if (isNpmAuthError(npmCode, text)) return 'auth';
  if (isNpmConnectivityError(npmCode, text)) return 'connectivity';
  return 'other';
}

function redactNpmSecrets(text: string): string {
  return redactDiagnosticText(text)
    .replace(/\bnpm_[A-Za-z0-9_-]{8,}\b/g, '[redacted token]')
    .replace(
      /((?:["']\s*)?(?:_authToken|_auth|_password)\b\s*(?:["']\s*)?[:=]\s*)(?:"(?:\\.|[^"\\])*"|'(?:\\.|[^'\\])*'|[^\s,;}&]+)/gi,
      '$1[redacted]',
    );
}

/**
 * Extract a concise, credential-redacted summary from npm stderr/error text,
 * prioritizing real `npm error` / `npm ERR!` lines so leading `npm warn` lines
 * do not consume the 300-character budget.
 */
export function extractNpmErrorSummary(raw: string, maxLen = 300): string {
  const lines = raw
    .split(/\r?\n/)
    .map((line) => line.trim())
    .filter((line) => line.length > 0);
  if (lines.length === 0) return '';

  const errorLines = lines.filter((line) => /^npm\s+(?:error|ERR!)\s+\S/i.test(line));
  let selected: string[];
  if (errorLines.length > 0) {
    const withoutLogPath = errorLines.filter(
      (line) => !/^npm\s+(?:error|ERR!)\s+A complete log of this run can be found in:/i.test(line),
    );
    selected = withoutLogPath.length > 0 ? withoutLogPath : errorLines;
  } else {
    const nonWarn = lines.filter((line) => !/^npm\s+warn(?:\s+|$)/i.test(line));
    selected = nonWarn.length > 0 ? nonWarn : lines;
  }

  // Redact before slicing and neutralize backticks so truncation cannot leave
  // an unclosed code span that breaks the trailing Fix command in Markdown.
  const sanitized = redactNpmSecrets(selected.join('; ')).replaceAll('`', "'");
  return sanitized.length > maxLen ? sanitized.slice(0, maxLen).trimEnd() : sanitized;
}

function formatInstallRemediation(
  npmCode: string | null,
  pkgRoot: string,
  kind?: 'auth' | 'connectivity' | 'other',
): string {
  const cmd = formatInlineCode(copilotRecoveryCommand(pkgRoot));
  const effectiveKind = kind ?? classifyInstallFailure(npmCode, '');
  if (effectiveKind === 'auth') {
    return (
      `Your configured npm registry returned 401 Unauthorized — refresh your credentials in \`~/.npmrc\` ` +
      `or set \`${NPM_REGISTRY_ENV}\` to an accessible npm registry/proxy, then run ${cmd}`
    );
  }
  if (effectiveKind === 'connectivity') {
    return (
      `Cannot reach the configured npm registry — if public npm is blocked on your network, set \`${NPM_REGISTRY_ENV}\` ` +
      `to an approved npm registry/proxy or configure \`~/.npmrc\`, then run ${cmd}`
    );
  }
  return `Fix: ${cmd}`;
}

/** Plain-text remediation hint for CLI / installer stderr output (no Markdown backticks). */
export function formatInstallFailureGuidance(fail: InstallFailure): string {
  const kind = fail.kind ?? classifyInstallFailure(fail.npmCode, fail.stderr);
  if (kind === 'auth') {
    return `Refresh your credentials in ~/.npmrc or set ${NPM_REGISTRY_ENV} to an accessible npm registry/proxy, then retry.`;
  }
  if (kind === 'connectivity') {
    return `If public npm is blocked on your network, set ${NPM_REGISTRY_ENV} to an approved npm registry/proxy (or configure ~/.npmrc) and retry.`;
  }
  return `Check npm registry access (or set ${NPM_REGISTRY_ENV}) and retry: ${copilotRecoveryCommand(fail.pkgRoot)}`;
}

/**
 * Walk up from this compiled module until a `package.json` named `twin-main`
 * is found. Returns that directory (the package root, where `node_modules`
 * lives). Works identically in dev (`dist/agent/sdk-manager.js`) and in the
 * installed bundle (`<installDir>/dist/agent/sdk-manager.js`) because the
 * bundle ships `dist/` intact.
 */
export function findPackageRoot(): string {
  let dir = dirname(fileURLToPath(import.meta.url));
  for (let i = 0; i < 8; i++) {
    const pj = join(dir, 'package.json');
    if (existsSync(pj)) {
      try {
        const parsed = JSON.parse(readFileSync(pj, 'utf8')) as { name?: string };
        if (parsed.name === 'twin-main') return dir;
      } catch {
        /* keep walking */
      }
    }
    const parent = dirname(dir);
    if (parent === dir) break;
    dir = parent;
  }
  // Fallback: two levels up from dist/agent/ (the conventional dev layout).
  return join(dirname(fileURLToPath(import.meta.url)), '..', '..');
}

/** Prefer the SDK's exact runtime snapshot over a possibly edited package pin. */
export function resolveCliVersion(pkgRoot = findPackageRoot()): string {
  const snapshot = sdkCompatibleCliRange(pkgRoot);
  if (snapshot && /^\d+\.\d+\.\d+(?:-[0-9A-Za-z.-]+)?$/.test(snapshot)) return snapshot;
  try {
    const pj = JSON.parse(readFileSync(join(pkgRoot, 'package.json'), 'utf8')) as {
      dependencies?: Record<string, string>;
      twinOptionalDeps?: Record<string, string>;
    };
    return (
      pj.dependencies?.[CLI_PACKAGE] ??
      pj.twinOptionalDeps?.[CLI_PACKAGE] ??
      CLI_VERSION_FALLBACK
    );
  } catch {
    return CLI_VERSION_FALLBACK;
  }
}

/**
 * The platform-specific CLI binary packages Twin validates and passes to the
 * SDK's explicit spawned connection. Linux includes both glibc and musl
 * variants. The installer, hydration and readiness share this host derivation.
 */
export function cliPlatformPackageNames(
  platform: NodeJS.Platform = process.platform,
  arch: string = process.arch,
): string[] {
  const variants = platform === 'linux' ? ['linux', 'linuxmusl'] : [platform];
  return variants.map((variant) => `@github/copilot-${variant}-${arch}`);
}

/** `@github/copilot-win32-x64` → `copilot-win32-x64` (the unscoped `bin` key and
 *  node_modules leaf). */
function unscopedName(pkg: string): string {
  const slash = pkg.indexOf('/');
  return slash >= 0 ? pkg.slice(slash + 1) : pkg;
}

/** A `require` anchored at `<pkgRoot>/node_modules` (NOT this module's location),
 *  so resolution honors the `pkgRoot` argument for sibling-install validation +
 *  unit-test fixtures. `createRequire` only uses the path to locate node_modules;
 *  the anchor file itself need not be loadable. */
function requireFrom(pkgRoot: string): NodeRequire {
  return createRequire(pathToFileURL(join(pkgRoot, 'package.json')));
}

/** The `./sdk` export target declared by a platform package's `exports` map
 *  (what the SDK resolves `${pkg}/sdk` to). Reads the package's OWN manifest so
 *  we track the real layout instead of hard-coding `sdk/index.js`. */
function sdkExportTarget(exports: unknown): string | null {
  if (!exports || typeof exports !== 'object') return null;
  const sub = (exports as Record<string, unknown>)['./sdk'];
  if (typeof sub === 'string') return sub;
  if (sub && typeof sub === 'object') {
    const cond = sub as Record<string, unknown>;
    // Only RUNTIME conditions — the SDK resolves `${pkg}/sdk` via
    // import.meta.resolve (import/default/node), NOT `types`. A types-only export
    // resolves for TypeScript but throws at runtime, so it must not count.
    for (const key of ['import', 'default', 'node']) {
      if (typeof cond[key] === 'string') return cond[key] as string;
    }
  }
  return null;
}

/** Loader (`@github/copilot`) state at `pkgRoot`: its dir + pinned version, or
 *  null when the manifest, its declared `bin.copilot` target, or a usable version
 *  string is missing (a bare/partial install — issue #126). */
function loaderState(pkgRoot: string): { dir: string; version: string; bin: string } | null {
  const dir = join(pkgRoot, 'node_modules', '@github', 'copilot');
  const manifest = join(dir, 'package.json');
  if (!existsSync(manifest)) return null;
  try {
    const pj = JSON.parse(readFileSync(manifest, 'utf8')) as {
      version?: string;
      bin?: { copilot?: string };
    };
    const bin = pj.bin?.copilot;
    if (!bin || !existsSync(join(dir, bin))) return null;
    if (typeof pj.version !== 'string' || !pj.version) return null;
    return { dir, version: pj.version, bin };
  } catch {
    return null;
  }
}

/**
 * Is the platform binary package `pkg` fully present + consistent at `pkgRoot`,
 * matching the loader's `version`? This is the check twin's predicate was
 * MISSING (the P0): @microsoft/copilot-sdk >= 1.0.6 resolves the platform package
 * (`@github/copilot-<platform>-<arch>`) DIRECTLY — not the `@github/copilot`
 * loader — so a present loader with a half-downloaded platform package made the
 * SDK throw "Could not resolve a @github/copilot platform package" on EVERY turn
 * while self-heal saw "installed" and never fired.
 *
 * Requires, for the platform package dir:
 *   - `package.json` present + parseable, `version` === loader version (the
 *     loader pins its platform `optionalDependencies` EXACTLY, so a mismatch is a
 *     broken/mixed tree),
 *   - its declared `bin` target (e.g. `copilot.exe`) exists,
 *   - legacy packages that declare `./sdk` retain both that target and `index.js`,
 *   - native-only packages export their declared binary directly, and
 *   - Node's resolver (anchored at pkgRoot) resolves the package's `.` export —
 *     the authoritative "the SDK can find this package" check.
 *
 * NOTE: we resolve the package's `.` export, NOT `${pkg}/sdk`, deliberately: the
 * `./sdk` subpath is export-gated to the `import` condition only, so a
 * `require`-context `resolve('${pkg}/sdk')` throws ERR_PACKAGE_PATH_NOT_EXPORTED
 * even on a HEALTHY tree (verified against 1.0.69). `import.meta.resolve` WOULD
 * match the `import` condition but is anchored at THIS module's URL and so can't
 * honor an arbitrary `pkgRoot`; resolving `.` (require-safe) plus existence-
 * checking the legacy targets gives the same guarantee for any pkgRoot.
 */
function platformPackageReady(pkgRoot: string, pkg: string, loaderVersion: string): boolean {
  const dir = join(pkgRoot, 'node_modules', ...pkg.split('/'));
  const manifest = join(dir, 'package.json');
  if (!existsSync(manifest)) return false;
  let pj: { version?: string; bin?: Record<string, string> | string; exports?: unknown };
  try {
    pj = JSON.parse(readFileSync(manifest, 'utf8'));
  } catch {
    return false;
  }
  if (pj.version !== loaderVersion) return false;
  const binTarget =
    typeof pj.bin === 'string'
      ? pj.bin
      : (pj.bin?.[unscopedName(pkg)] ?? (pj.bin ? Object.values(pj.bin)[0] : undefined));
  if (!binTarget || !existsSync(join(dir, binTarget))) return false;
  const legacy = pj.exports && typeof pj.exports === 'object' && './sdk' in pj.exports;
  if (legacy) {
    const sdkTarget = sdkExportTarget(pj.exports);
    if (!existsSync(join(dir, 'index.js')) || !sdkTarget || !existsSync(join(dir, sdkTarget))) return false;
  }
  try {
    const entry = requireFrom(pkgRoot).resolve(pkg);
    if (!legacy && realpathSync(entry) !== realpathSync(join(dir, binTarget))) return false;
  } catch {
    return false;
  }
  return true;
}

/** Which CLI layer or compatibility check failed, for readiness detail. */
export type CopilotCliMissing = 'loader' | 'platform' | 'version' | null;

export interface CopilotCliState {
  installed: boolean;
  /** Which layer is missing when not installed. */
  missing: CopilotCliMissing;
  /** The platform binary package that validated (when installed) — for hydration + logs. */
  platformPackage: string | null;
  /** The matched loader/platform version (when the loader is present). */
  version: string | null;
}

/**
 * Full CLI-install state at `pkgRoot`: the loader (`@github/copilot`) AND a
 * matching platform binary package (`@github/copilot-<platform>-<arch>`) must
 * BOTH be present, consistent, resolvable and SDK-compatible. Returns the failure so
 * the Settings readiness check can say WHAT to fix. `isCopilotCliInstalled` is
 * the boolean view every gate uses; hardening it here fixes all call sites at
 * once.
 */
export function copilotCliState(pkgRoot = findPackageRoot()): CopilotCliState {
  const loader = loaderState(pkgRoot);
  if (!loader) return { installed: false, missing: 'loader', platformPackage: null, version: null };
  // A complete newer CLI can still speak a protocol this SDK cannot drive.
  const compatible = sdkCompatibleCliRange(pkgRoot) ?? resolveCliVersion(pkgRoot);
  if (loader.version !== compatible && maxSatisfyingStable([loader.version], compatible) !== loader.version) {
    return { installed: false, missing: 'version', platformPackage: null, version: loader.version };
  }
  for (const pkg of cliPlatformPackageNames()) {
    if (platformPackageReady(pkgRoot, pkg, loader.version)) {
      return { installed: true, missing: null, platformPackage: pkg, version: loader.version };
    }
  }
  return { installed: false, missing: 'platform', platformPackage: null, version: loader.version };
}

/**
 * Is the `@github/copilot` CLI present AND runnable in `<pkgRoot>/node_modules`?
 *
 * Requires BOTH the loader manifest + its `bin.copilot` entrypoint AND a
 * matching, resolvable platform binary package — a bare/partial install of
 * either is NOT "installed". Treating a present-loader-but-missing-platform tree
 * as installed is exactly what let @microsoft/copilot-sdk throw "Could not resolve a
 * @github/copilot platform package" on every turn while boot/last-resort
 * self-heal (`ensureCopilotCli`/`requireCopilotCli`) never re-hydrated it.
 */
export function isCopilotCliInstalled(pkgRoot = findPackageRoot()): boolean {
  return copilotCliState(pkgRoot).installed;
}

/** Use the same validated platform package for the runtime and readiness checks. */
export function resolveCopilotCliPath(pkgRoot = findPackageRoot()): string {
  const state = copilotCliState(pkgRoot);
  if (!state.installed || !state.platformPackage) {
    throw new Error(`COPILOT_CLI_UNAVAILABLE: no complete Copilot CLI installation in ${pkgRoot}`);
  }
  return requireFrom(pkgRoot).resolve(state.platformPackage);
}

/**
 * Run `npm install <specs...>` into `<pkgRoot>/node_modules`. Resolves on exit 0,
 * rejects on non-zero / timeout / spawn error with an Error carrying the npm
 * error `code` and `stderr` so the caller can decide whether it's a feed/version
 * gap worth retrying. Async (spawn) so the event loop keeps servicing the relay
 * heartbeat during the ~400 MB (loader + platform binary) download.
 *
 * `preferOffline` adds `--prefer-offline` (fast cache hit for a re-install of the
 * SAME version); callers drop it on a retry to force a fresh fetch — a partial
 * cache can otherwise silently skip the platform tarball. `timeoutMs` defaults to
 * 900 s: ~400 MB over a corp VPN can't sustain the >1.4 MB/s that 300 s implied.
 */
function runNpmInstall(
  specs: string[],
  pkgRoot: string,
  opts: { preferOffline: boolean; timeoutMs?: number; registryArgs?: string[] } = { preferOffline: true },
): Promise<void> {
  const timeoutMs = opts.timeoutMs ?? 900_000;
  const specLabel = specs.join(' ');
  const registryArgs = opts.registryArgs ?? npmRegistryArgs(process.env, { cwd: pkgRoot });
  return new Promise<void>((resolve, reject) => {
    const args = ['install', '--no-save', '--no-audit', '--no-fund', ...registryArgs];
    if (opts.preferOffline) args.push('--prefer-offline');
    args.push(...specs);
    const child = spawn('npm', args, {
      cwd: pkgRoot,
      stdio: ['ignore', 'ignore', 'pipe'],
      shell: process.platform === 'win32',
      windowsHide: true,
    });
    let stderr = '';
    child.stderr?.on('data', (d) => {
      stderr += d.toString();
    });
    const timer = setTimeout(() => {
      child.kill();
      const e = new Error(
        `npm install ${specLabel} timed out after ${Math.round(timeoutMs / 1000)}s`,
      ) as Error & {
        npmCode?: string;
        stderr?: string;
      };
      e.npmCode = 'ETIMEDOUT';
      e.stderr = stderr;
      reject(e);
    }, timeoutMs);
    child.on('error', (err) => {
      clearTimeout(timer);
      (err as Error & { stderr?: string }).stderr = stderr;
      reject(err);
    });
    child.on('close', (code) => {
      clearTimeout(timer);
      if (code === 0) {
        resolve();
        return;
      }
      const npmCode = extractNpmErrorCode(stderr);
      const summary = extractNpmErrorSummary(stderr);
      const e = new Error(
        `npm install ${specLabel} exited ${code}${npmCode ? ` (${npmCode})` : ''}${summary ? `: ${summary}` : ''}`,
      ) as Error & { npmCode?: string; stderr?: string };
      e.npmCode = npmCode ?? undefined;
      e.stderr = stderr;
      reject(e);
    });
  });
}

/**
 * Read the bundled `@microsoft/copilot-sdk`'s declared compatible `@github/copilot`
 * range (a caret like `^1.0.69`) or exact runtime snapshot from its package.json.
 * The SDK is the
 * authority on which CLI layout it can drive — it resolves the CLI at runtime —
 * so honoring THIS range keeps a fallback install within a version the SDK
 * actually supports, and it auto-tracks future SDK bumps. Returns null if the SDK
 * manifest can't be read (callers derive a conservative `^<pinned>` instead).
 */
export function sdkCompatibleCliRange(pkgRoot = findPackageRoot()): string | null {
  try {
    const sdkPj = JSON.parse(
      readFileSync(join(pkgRoot, 'node_modules', '@microsoft', 'copilot-sdk', 'package.json'), 'utf8'),
    ) as { dependencies?: Record<string, string>; copilotCliVersion?: string };
    const r = sdkPj.dependencies?.[CLI_PACKAGE] ?? sdkPj.copilotCliVersion;
    return typeof r === 'string' && r.trim() ? r.trim() : null;
  } catch {
    return null;
  }
}

/** Parse a plain STABLE `major.minor.patch`. Returns null for prereleases
 *  (anything with `-`) or non-semver input — the CLI fallback only ever targets
 *  stable releases. */
function parseStable(v: string): [number, number, number] | null {
  const m = /^(\d+)\.(\d+)\.(\d+)$/.exec(v.trim());
  return m ? [Number(m[1]), Number(m[2]), Number(m[3])] : null;
}

function cmpVer(a: [number, number, number], b: [number, number, number]): number {
  return a[0] - b[0] || a[1] - b[1] || a[2] - b[2];
}

/** Does stable version `v` satisfy a caret range `^A.B.C`? Caret allows
 *  `>=A.B.C <(A+1).0.0` for A>=1 — the only range shape `@microsoft/copilot-sdk`
 *  declares for its CLI dep. Non-caret / `^0.x` / unparseable ranges → false so
 *  the caller stays conservative rather than guessing. */
function satisfiesCaret(v: [number, number, number], range: string): boolean {
  const m = /^\^(\d+)\.(\d+)\.(\d+)$/.exec(range.trim());
  if (!m) return false;
  const min: [number, number, number] = [Number(m[1]), Number(m[2]), Number(m[3])];
  if (min[0] < 1) return false; // ^0.x has narrower semantics; out of our domain
  return v[0] === min[0] && cmpVer(v, min) >= 0; // same major, at or above the floor
}

/** Newest STABLE version satisfying the SDK's caret range or exact snapshot.
 *  Exported for unit tests — the core of the SDK-compatible CLI fallback. */
export function maxSatisfyingStable(versions: string[], range: string): string | null {
  if (parseStable(range)) return versions.includes(range) ? range : null;
  let best: [number, number, number] | null = null;
  let bestStr: string | null = null;
  for (const raw of versions) {
    const pv = parseStable(raw);
    if (!pv || !satisfiesCaret(pv, range)) continue;
    if (!best || cmpVer(pv, best) > 0) {
      best = pv;
      bestStr = raw.trim();
    }
  }
  return bestStr;
}

/**
 * Ask the registry for every published `@github/copilot` version and return the
 * newest STABLE one that satisfies `range` (the bundled SDK's declared compatible
 * CLI range, e.g. `^1.0.69`). Used as the fallback target when the pinned exact
 * version isn't on the user's feed (issue #42). Unlike a blind `latest` lookup,
 * this can never jump to a CLI major/minor the bundled SDK can't drive — the very
 * drift behind the "Copilot CLI not found at ...index.js" failures. Returns null
 * on any failure — callers treat that as "no fallback available".
 */
function npmViewCompatibleVersion(
  pkgRoot: string,
  range: string,
  registryArgs: string[] = npmRegistryArgs(process.env, { cwd: pkgRoot }),
): Promise<string | null> {
  return new Promise<string | null>((resolve) => {
    const child = spawn('npm', ['view', CLI_PACKAGE, 'versions', '--json', ...registryArgs], {
      cwd: pkgRoot,
      stdio: ['ignore', 'pipe', 'ignore'],
      shell: process.platform === 'win32',
      windowsHide: true,
    });
    let out = '';
    child.stdout?.on('data', (d) => {
      out += d.toString();
    });
    const timer = setTimeout(() => {
      child.kill();
      resolve(null);
    }, 30_000);
    child.on('error', () => {
      clearTimeout(timer);
      resolve(null);
    });
    child.on('close', () => {
      clearTimeout(timer);
      try {
        const parsed = JSON.parse(out) as unknown;
        const list = Array.isArray(parsed)
          ? (parsed as string[])
          : typeof parsed === 'string'
            ? [parsed]
            : [];
        resolve(maxSatisfyingStable(list, range));
      } catch {
        resolve(null);
      }
    });
  });
}

/** Persist a failure to module state, emit a structured log with SHORT fields
 *  (immune to the logger's 120-char field cap) + a copy-pasteable Fix, then
 *  throw a clean Error that itself carries the FULL spec + recovery hint. */
function recordAndThrow(err: unknown, spec: string, pkgRoot: string): never {
  const e = err as Error & { npmCode?: string; stderr?: string };
  const rawDetail = e.stderr?.trim() ? e.stderr : (e.message ?? '');
  const npmCode = e.npmCode ?? extractNpmErrorCode(rawDetail);
  const summary = extractNpmErrorSummary(rawDetail);
  const kind = classifyInstallFailure(npmCode, rawDetail);
  lastInstallError = { spec, npmCode, kind, stderr: summary, pkgRoot, at: new Date().toISOString() };
  slog.error('optional CLI install failed', {
    spec,
    npmCode: npmCode ?? 'unknown',
    pkgRoot,
    fix: copilotRecoveryCommand(pkgRoot),
  });
  const detail = summary ? `: ${summary}` : '';
  throw new Error(
    `npm install ${spec} failed${npmCode ? ` (${npmCode})` : ''}${detail}. ` +
      formatInstallRemediation(npmCode, pkgRoot, kind),
  );
}

/** The platform binary package spec(s) to install EXPLICITLY alongside the
 *  loader, promoting them from silently-skippable `optionalDependencies` to
 *  required targets — so a failed platform download becomes a non-zero npm exit,
 *  not a green half-install (the P0). On win32/darwin there's exactly one
 *  platform package, which we pin. On linux there are TWO candidate variants
 *  (glibc + musl) and only one fits the host; we can't tell which pre-install
 *  (that needs detect-libc, which the loader pulls), and requiring BOTH would
 *  wrongly fail a healthy glibc host when the musl tarball is missing — so on
 *  linux we install just the loader explicitly and let its optionalDependencies
 *  fetch the right binary (the hardened predicate + retry still catch a genuine
 *  miss). */
function platformInstallSpecs(version: string): string[] {
  const names = cliPlatformPackageNames();
  return names.length === 1 ? [`${names[0]}@${version}`] : [];
}

/**
 * Install the `@github/copilot` CLI (loader + platform binary package) into
 * `<pkgRoot>/node_modules`. Tries the pinned exact version first (reproducible
 * happy path); if that version isn't resolvable on the user's registry feed
 * (ETARGET / E404 / "no matching version" — issue #42, e.g. a corp proxy lagging
 * the public registry), it discovers an available version (`npm view`) and
 * retries ONCE at that version. On any OTHER failure (timeout / transient
 * network / a partial cache silently skipping the platform tarball) it retries
 * ONCE without `--prefer-offline` to force a fresh fetch. Rejects on final
 * failure — after recording it for the Settings readiness check — and backs off
 * so a persistently offline machine doesn't spawn npm on every turn.
 */
/** Run an install, then VERIFY the tree is actually usable. npm can exit 0 while
 *  a platform binary optionalDependency silently skips (notably on linux, where
 *  we don't pin the platform package explicitly) — treating that exit-0 as
 *  success would clear the error, bypass backoff, and hot-loop the network
 *  install on every turn. So a "successful" npm that leaves the CLI unresolvable
 *  is a failure (EINCOMPLETE). */
async function runInstallAndVerify(
  specs: string[],
  pkgRoot: string,
  opts: { preferOffline: boolean; registryArgs?: string[] },
): Promise<void> {
  await runNpmInstall(specs, pkgRoot, opts);
  if (!isCopilotCliInstalled(pkgRoot)) {
    const e = new Error(
      `npm install ${specs.join(' ')} exited 0 but the @github/copilot CLI is still ` +
        `not resolvable in ${pkgRoot} (a platform binary optionalDependency likely skipped)`,
    ) as Error & { npmCode?: string; stderr?: string };
    e.npmCode = 'EINCOMPLETE';
    throw e;
  }
}

export async function installCopilotCli(pkgRoot = findPackageRoot()): Promise<void> {
  const registryArgs = npmRegistryArgs(process.env, { cwd: pkgRoot });
  // Backoff: if we failed recently, re-throw the cached failure WITHOUT spawning
  // npm again (requireCopilotCli is the per-turn last resort — don't hammer it).
  const sinceLast = Date.now() - lastInstallAttemptAt;
  if (lastInstallError && sinceLast < INSTALL_RETRY_BACKOFF_MS) {
    const retryInS = Math.ceil((INSTALL_RETRY_BACKOFF_MS - sinceLast) / 1000);
    slog.warn('skipping CLI install retry (backoff after recent failure)', {
      spec: lastInstallError.spec,
      npmCode: lastInstallError.npmCode ?? 'unknown',
      retryInS,
    });
    throw new Error(
      `npm install ${lastInstallError.spec} failed ~${Math.round(sinceLast / 1000)}s ago ` +
        `(${lastInstallError.npmCode ?? 'error'}); backing off ${retryInS}s before retry. ` +
        formatInstallRemediation(lastInstallError.npmCode, pkgRoot, lastInstallError.kind),
    );
  }
  lastInstallAttemptAt = Date.now();

  const pinned = resolveCliVersion(pkgRoot);
  const exactSpecs = [`${CLI_PACKAGE}@${pinned}`, ...platformInstallSpecs(pinned)];
  const exactLabel = exactSpecs.join(' ');
  const target = resolveEffectiveNpmRegistryForPackage(CLI_PACKAGE, process.env, { cwd: pkgRoot });
  const preflight = await preflightNpmRegistry(target.registry, { skip: target.skipPreflight });
  if (!preflight.ok) {
    const preflightErr = new Error(preflight.message) as Error & { npmCode?: string; stderr?: string };
    preflightErr.npmCode = preflight.code ?? 'EREGISTRY_UNREACHABLE';
    preflightErr.stderr = preflight.message;
    slog.warn('CLI install registry preflight failed — skipping npm install', {
      spec: exactLabel,
      registry: preflight.registry,
      npmCode: preflightErr.npmCode,
      pkgRoot,
    });
    recordAndThrow(preflightErr, exactLabel, pkgRoot);
  }
  slog.info('installing optional CLI', { spec: exactLabel, pkgRoot });
  try {
    await runInstallAndVerify(exactSpecs, pkgRoot, { preferOffline: true, registryArgs });
    lastInstallError = null;
    slog.info('optional CLI installed', { spec: exactLabel });
    return;
  } catch (err) {
    const e = err as Error & { npmCode?: string; stderr?: string };
    const rawProbe = e.stderr ?? e.message ?? '';
    const npmCode = e.npmCode ?? extractNpmErrorCode(rawProbe);
    if (isNpmAuthError(npmCode, rawProbe)) {
      slog.warn('CLI install failed with npm registry 401 Unauthorized — skipping retry', {
        spec: exactLabel,
        npmCode: npmCode ?? 'E401',
        pkgRoot,
      });
      recordAndThrow(err, exactLabel, pkgRoot);
    }
    if (isNpmConnectivityError(npmCode, rawProbe)) {
      slog.warn('CLI install failed with npm registry TLS/connectivity error — skipping retry', {
        spec: exactLabel,
        npmCode: npmCode ?? 'EREGISTRY_UNREACHABLE',
        pkgRoot,
      });
      recordAndThrow(err, exactLabel, pkgRoot);
    }
    const probe = `${npmCode ?? ''} ${rawProbe}`;
    const isVersionGap =
      npmCode === 'ETARGET' || npmCode === 'E404' || /notarget|no matching version/i.test(probe);
    if (isVersionGap) {
      const range = sdkCompatibleCliRange(pkgRoot) ?? `^${pinned}`;
      slog.warn('pinned CLI version not resolvable on this feed — attempting SDK-compatible fallback', {
        spec: exactLabel,
        npmCode: npmCode ?? 'unknown',
        range,
        pkgRoot,
      });
      const avail = await npmViewCompatibleVersion(pkgRoot, range, registryArgs);
      if (avail && avail !== pinned) {
        const fbSpecs = [`${CLI_PACKAGE}@${avail}`, ...platformInstallSpecs(avail)];
        const fbLabel = fbSpecs.join(' ');
        try {
          await runInstallAndVerify(fbSpecs, pkgRoot, { preferOffline: false, registryArgs });
          lastInstallError = null;
          slog.warn('optional CLI installed via SDK-compatible fallback version', {
            requested: exactLabel,
            installed: fbLabel,
            range,
            pkgRoot,
          });
          return;
        } catch (err2) {
          recordAndThrow(err2, fbLabel, pkgRoot);
        }
      }
      slog.warn('no distinct SDK-compatible fallback version — retrying pinned online', {
        spec: exactLabel,
        range,
        probed: avail ?? 'none',
        pkgRoot,
      });
    }
    // Transient / timeout / partial-cache skip / stale-offline ETARGET where the
    // pinned version IS available online: retry pinned ONCE without --prefer-offline.
    try {
      slog.warn('retrying CLI install without --prefer-offline', { spec: exactLabel, pkgRoot });
      await runInstallAndVerify(exactSpecs, pkgRoot, { preferOffline: false, registryArgs });
      lastInstallError = null;
      slog.info('optional CLI installed on retry (no --prefer-offline)', { spec: exactLabel });
      return;
    } catch (err3) {
      recordAndThrow(err3, exactLabel, pkgRoot);
    }
  }
}

// ── Hydration: repair the CLI by COPYING it from a healthy sibling install ────
// On an upgrade, the fresh `~/.twin/twin-main-<version>` dir starts with NO CLI
// (build-bundle.ps1 strips every @github/copilot* except copilot-sdk), so the
// installer/self-heal must re-add ~400 MB over the network EVERY upgrade — the
// exact step that times out on a slow/corp link and leaves the P0 half-install.
// But a PREVIOUS version dir usually still holds a matching, validated copy;
// copying it (NVMe, ~1–2 s) is the fast, offline, reliable repair. Copy (not
// hardlink/junction) is a deliberate owner decision.

/** Parse `twin-main-0.6.8[-rc1]` → [0,6,8] for newest-first ordering;
 *  unparseable → [0,0,0] (sorted last). */
function parseInstallDirVersion(name: string): [number, number, number] {
  const m = /^twin-main-(\d+)\.(\d+)\.(\d+)/.exec(name);
  return m ? [Number(m[1]), Number(m[2]), Number(m[3])] : [0, 0, 0];
}

/**
 * Find a sibling twin-main install to hydrate the CLI FROM: the newest-version
 * `twin-main-*` dir under `pkgRoot`'s parent (`~/.twin/`), excluding `pkgRoot`,
 * that carries a HEALTHY CLI (`copilotCliState().installed`) at the SAME pinned
 * version THIS install wants. Every candidate is fully re-validated — we do NOT
 * "assume the previous dir is good" (a half-downloaded carcass like the observed
 * 0.6.6 must be rejected). Returns the source dir + which platform package
 * validated there, or null.
 */
export function findCliHydrationSource(
  pkgRoot = findPackageRoot(),
  pinned = resolveCliVersion(pkgRoot),
): { dir: string; platformPackage: string; version: string } | null {
  const parent = dirname(pkgRoot);
  const self = basename(pkgRoot);
  let entries: string[];
  try {
    entries = readdirSync(parent);
  } catch {
    return null;
  }
  const candidates = entries
    .filter((n) => n !== self && /^twin-main-/.test(n))
    .sort((a, b) => {
      const va = parseInstallDirVersion(a);
      const vb = parseInstallDirVersion(b);
      return vb[0] - va[0] || vb[1] - va[1] || vb[2] - va[2];
    });
  for (const name of candidates) {
    const dir = join(parent, name);
    const st = copilotCliState(dir);
    if (st.installed && st.platformPackage && st.version === pinned) {
      return { dir, platformPackage: st.platformPackage, version: st.version };
    }
  }
  return null;
}

/** Recursively copy `srcDir` → `destDir`. win32: robocopy (fast, long-path safe;
 *  exit code < 8 == success, >= 8 == failure — a non-zero exit is NOT necessarily
 *  an error). Elsewhere: fs.cp. */
async function copyDirInto(srcDir: string, destDir: string): Promise<void> {
  if (process.platform === 'win32') {
    await new Promise<void>((resolve, reject) => {
      const child = spawn(
        'robocopy',
        [srcDir, destDir, '/E', '/R:0', '/W:0', '/NFL', '/NDL', '/NJH', '/NJS', '/NP'],
        { stdio: 'ignore', windowsHide: true },
      );
      child.on('error', reject);
      child.on('close', (code) => {
        if ((code ?? 16) < 8) resolve();
        else reject(new Error(`robocopy ${srcDir} -> ${destDir} exited ${code}`));
      });
    });
  } else {
    await fspCp(srcDir, destDir, { recursive: true, force: true });
  }
}

/** Copy the loader's direct runtime deps (currently just `detect-libc`, which
 *  `npm-loader.js` statically imports) from the source install into `pkgRoot`
 *  when missing, so the `.bin/copilot` shim path works post-hydration (the SDK
 *  path doesn't need them, but resolveCopilotCommand's local sub-agent launch
 *  does). Shallow — the one dep is self-contained; logged so a future
 *  dep-of-a-dep gap is diagnosable. */
async function hydrateLoaderDeps(srcRoot: string, pkgRoot: string, loaderDir: string): Promise<void> {
  let deps: Record<string, string> = {};
  try {
    deps =
      (
        JSON.parse(readFileSync(join(loaderDir, 'package.json'), 'utf8')) as {
          dependencies?: Record<string, string>;
        }
      ).dependencies ?? {};
  } catch {
    return;
  }
  for (const dep of Object.keys(deps)) {
    const from = join(srcRoot, 'node_modules', ...dep.split('/'));
    const to = join(pkgRoot, 'node_modules', ...dep.split('/'));
    if (existsSync(to) || !existsSync(from)) continue;
    try {
      await copyDirInto(from, to);
      slog.info('hydrated loader dep', { dep });
    } catch (err) {
      slog.warn('failed to hydrate loader dep (non-fatal)', { dep, err: (err as Error).message });
    }
  }
}

/** Copy `.bin/copilot*` shims (relative-path npm shims) from source → pkgRoot so
 *  resolveCopilotCommand()'s `<pkgRoot>/node_modules/.bin/copilot.cmd` exists. */
function hydrateBinShims(srcRoot: string, pkgRoot: string): void {
  const srcBin = join(srcRoot, 'node_modules', '.bin');
  const destBin = join(pkgRoot, 'node_modules', '.bin');
  let names: string[];
  try {
    names = readdirSync(srcBin).filter((n) => /^copilot(\.\w+)?$/.test(n));
  } catch {
    return;
  }
  if (!names.length) return;
  try {
    mkdirSync(destBin, { recursive: true });
  } catch {
    /* ignore */
  }
  for (const n of names) {
    try {
      copyFileSync(join(srcBin, n), join(destBin, n));
    } catch (err) {
      slog.warn('failed to copy .bin shim (non-fatal)', { shim: n, err: (err as Error).message });
    }
  }
}

function removeDirSafe(dir: string): void {
  try {
    rmSync(dir, { recursive: true, force: true });
  } catch {
    /* best-effort */
  }
}

/**
 * Hydrate the CLI by COPYING it from a healthy sibling install instead of a
 * ~400 MB network install. Pure optimization: RE-VALIDATES after copy and, on
 * any failure, cleans up the partial copy and returns false so the caller falls
 * through to the network install — hydration is never a new way to end up in a
 * broken state. Returns true only when the copied tree passes the same hardened
 * predicate. Clears `lastInstallError` on success.
 */
export async function hydrateCliFromSibling(pkgRoot = findPackageRoot()): Promise<boolean> {
  const pinned = resolveCliVersion(pkgRoot);
  const src = findCliHydrationSource(pkgRoot, pinned);
  if (!src) {
    slog.info('CLI hydration skipped — no healthy sibling install at pinned version', {
      pkgRoot,
      pinned,
    });
    return false;
  }
  const platParts = src.platformPackage.split('/');
  const loaderDest = join(pkgRoot, 'node_modules', '@github', 'copilot');
  const platDest = join(pkgRoot, 'node_modules', ...platParts);
  slog.info('hydrating @github/copilot CLI from sibling install', {
    source: src.dir,
    version: pinned,
    platform: src.platformPackage,
  });
  try {
    mkdirSync(join(pkgRoot, 'node_modules', '@github'), { recursive: true });
    await copyDirInto(join(src.dir, 'node_modules', '@github', 'copilot'), loaderDest);
    await copyDirInto(join(src.dir, 'node_modules', ...platParts), platDest);
    await hydrateLoaderDeps(src.dir, pkgRoot, loaderDest);
    hydrateBinShims(src.dir, pkgRoot);
    if (isCopilotCliInstalled(pkgRoot)) {
      lastInstallError = null;
      slog.info('CLI hydrated from sibling install', { source: src.dir, version: pinned });
      return true;
    }
    slog.warn('CLI hydration validation failed after copy — cleaning up, will network-install', {
      source: src.dir,
    });
  } catch (err) {
    slog.warn('CLI hydration copy failed — will network-install', {
      source: src.dir,
      err: (err as Error).message,
    });
  }
  removeDirSafe(loaderDest);
  removeDirSafe(platDest);
  return false;
}

/**
 * Best-effort, non-fatal: install the CLI if it's missing. Called at boot so
 * the first Copilot session doesn't pay the install latency. Never throws —
 * if it fails, `getOrCreateCopilotClient()` will surface a clear runtime error
 * (and `requireCopilotCli()` retries the install as a last resort).
 */
export async function ensureCopilotCli(pkgRoot = findPackageRoot()): Promise<boolean> {
  if (isCopilotCliInstalled(pkgRoot)) return true;
  // Fast path: copy a matching, validated CLI from a sibling version dir before
  // paying for the ~400 MB network install. This also repairs ALREADY-broken
  // installs on their next boot, without waiting for another release.
  if (await hydrateCliFromSibling(pkgRoot)) return true;
  slog.warn('@github/copilot CLI missing or incompatible — installing (one-time, ~400 MB)', {
    installed: copilotCliState(pkgRoot).version,
    required: sdkCompatibleCliRange(pkgRoot) ?? resolveCliVersion(pkgRoot),
  });
  try {
    await installCopilotCli(pkgRoot);
    return isCopilotCliInstalled(pkgRoot);
  } catch (err) {
    slog.warn('optional CLI install failed (will retry on first use)', {
      err: (err as Error).message,
    });
    return false;
  }
}

/**
 * Ensure the CLI is present right before it's needed, installing as a last
 * resort if the boot-time `ensureCopilotCli()` was skipped or failed. Throws a
 * clear, stable error if it still can't be made available.
 */
export async function requireCopilotCli(pkgRoot = findPackageRoot()): Promise<void> {
  if (isCopilotCliInstalled(pkgRoot)) return;
  // Try the offline sibling-copy repair before the network install (also the
  // per-turn last-resort path — hydration keeps a broken upgrade recoverable
  // even mid-conversation).
  if (await hydrateCliFromSibling(pkgRoot)) return;
  await installCopilotCli(pkgRoot); // rejects on failure
  if (!isCopilotCliInstalled(pkgRoot)) {
    throw new Error(
      'COPILOT_CLI_UNAVAILABLE: @github/copilot CLI is required for Copilot ' +
        `sessions but could not be installed into ${pkgRoot}. Fix: ${copilotRecoveryCommand(pkgRoot)}`,
    );
  }
}
