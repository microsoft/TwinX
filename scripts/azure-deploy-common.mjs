// Copyright (c) Microsoft Corporation.
// Licensed under the MIT License.

// Shared zero-dependency helper for cross-platform Azure provisioning and
// deployment scripts (.mjs) across twin-relay, twin-peer-service, and
// twin-identity-provider. Uses only Node.js built-ins and token-only `az` CLI
// execution with zero shell interpolation.

import { spawnSync } from 'node:child_process';
import { randomUUID } from 'node:crypto';
import {
  closeSync,
  existsSync,
  openSync,
  readdirSync,
  readFileSync,
  rmSync,
  statSync,
  writeFileSync,
  writeSync,
} from 'node:fs';
import { tmpdir } from 'node:os';
import {
  basename,
  delimiter,
  dirname,
  extname,
  isAbsolute,
  join,
  resolve,
  sep,
} from 'node:path';
import { fileURLToPath } from 'node:url';
import { parseArgs } from 'node:util';
import * as zlib from 'node:zlib';

export const GUID_RE = /^[0-9a-f]{8}(?:-[0-9a-f]{4}){3}-[0-9a-f]{12}$/i;
const RESOURCE_NAME_RE = /^[A-Za-z0-9][A-Za-z0-9._()-]{0,89}$/;
const WEB_APP_NAME_RE = /^[a-z0-9][a-z0-9-]{0,58}[a-z0-9]$/;
const STORAGE_ACCOUNT_RE = /^[a-z0-9]{3,24}$/;
const CONTAINER_NAME_RE = /^[a-z0-9](?:[a-z0-9]|-(?!-)){1,61}[a-z0-9]$/;
const TABLE_NAME_RE = /^[A-Za-z][A-Za-z0-9]{2,62}$/;
const UNSAFE_CMD_RE = /[\x00-\x1f\x7f%&|<>^!"\r\n]/;
const DISABLED_URL_VALUES = new Set(['off', 'none', 'false', '0']);

export function isMainModule(metaUrl) {
  if (!process.argv[1]) return false;
  const self = resolve(fileURLToPath(metaUrl));
  const entry = resolve(process.argv[1]);
  return process.platform === 'win32'
    ? self.toLowerCase() === entry.toLowerCase()
    : self === entry;
}

export function normalizeLocation(value) {
  return String(value ?? '').replace(/\s+/g, '').toLowerCase();
}

export function assertGuid(value, label) {
  const trimmed = String(value ?? '').trim();
  if (!GUID_RE.test(trimmed)) {
    throw new Error(`${label} must be a GUID`);
  }
  return trimmed;
}

export function assertResourceName(value, label, minLen = 1) {
  const trimmed = String(value ?? '').trim();
  if (trimmed.length < minLen || !RESOURCE_NAME_RE.test(trimmed)) {
    throw new Error(`Invalid ${label}: ${value}`);
  }
  return trimmed;
}

export function assertWebAppName(value, label = 'web-app-name') {
  const normalized = String(value ?? '').trim().toLowerCase();
  if (!WEB_APP_NAME_RE.test(normalized)) {
    throw new Error(
      `Invalid ${label}: ${value} (2-60 lowercase letters, digits, or hyphens)`,
    );
  }
  return normalized;
}

export function assertStorageAccount(value, label = 'storage-account') {
  const normalized = String(value ?? '').trim().toLowerCase();
  if (!STORAGE_ACCOUNT_RE.test(normalized)) {
    throw new Error(
      `Invalid ${label}: ${value} (3-24 lowercase letters or digits)`,
    );
  }
  return normalized;
}

export function assertContainerName(value, label = 'package-container') {
  const trimmed = String(value ?? '').trim();
  if (!CONTAINER_NAME_RE.test(trimmed)) {
    throw new Error(`Invalid ${label}: ${value}`);
  }
  return trimmed;
}

export function assertTableName(value, label = 'table-name') {
  const trimmed = String(value ?? '').trim();
  if (!TABLE_NAME_RE.test(trimmed)) {
    throw new Error(`Invalid Azure Table name (${label}): ${value}`);
  }
  return trimmed;
}

export function assertHttpsOrigin(value, label) {
  let parsed;
  try {
    parsed = new URL(String(value ?? '').trim());
  } catch {
    throw new Error(`${label} must be an HTTPS origin only: ${value}`);
  }
  if (
    parsed.protocol !== 'https:' ||
    parsed.pathname !== '/' ||
    parsed.search ||
    parsed.hash ||
    parsed.username ||
    parsed.password ||
    parsed.port !== ''
  ) {
    throw new Error(`${label} must be an HTTPS origin only: ${value}`);
  }
  return parsed.origin;
}

export function assertHttpsUrlOrDisabled(value, label) {
  const trimmed = String(value ?? '').trim();
  if (!trimmed || DISABLED_URL_VALUES.has(trimmed.toLowerCase())) {
    return trimmed;
  }
  let parsed;
  try {
    parsed = new URL(trimmed);
  } catch {
    throw new Error(
      `${label} must be an HTTPS URL without credentials (or 'off')`,
    );
  }
  if (parsed.protocol !== 'https:' || parsed.username || parsed.password) {
    throw new Error(
      `${label} must be an HTTPS URL without credentials (or 'off')`,
    );
  }
  return trimmed;
}

export function assertServicePlanId(
  value,
  subscriptionId,
  label = 'service-plan-resource-id',
) {
  const trimmed = String(value ?? '').trim();
  const escapedSub = subscriptionId.replace(/[.*+?^${}()|[\]\\]/g, '\\$&');
  const pattern = new RegExp(
    `^/subscriptions/${escapedSub}/resourceGroups/[^/]+/providers/Microsoft\\.Web/serverfarms/[^/]+$`,
    'i',
  );
  if (!pattern.test(trimmed)) {
    throw new Error(
      `${label} must be an exact App Service Plan ARM ID in subscription ${subscriptionId}`,
    );
  }
  return trimmed;
}

export function splitCsvValues(values) {
  const list = Array.isArray(values) ? values : values ? [values] : [];
  return list
    .flatMap((entry) => String(entry).split(','))
    .map((item) => item.trim())
    .filter(Boolean);
}

export function parseCli(argv, options, usage) {
  let parsed;
  try {
    parsed = parseArgs({
      args: argv,
      options: {
        help: { type: 'boolean', short: 'h', default: false },
        ...options,
      },
      strict: true,
      allowPositionals: false,
    });
  } catch (err) {
    const detail = err instanceof Error ? err.message : String(err);
    throw new Error(`${detail}\n\n${usage}`);
  }
  return parsed.values;
}

export function requireFlag(values, key, flagName) {
  const raw = values[key];
  if (
    raw === undefined ||
    raw === null ||
    (typeof raw === 'string' && raw.trim() === '') ||
    (Array.isArray(raw) && raw.length === 0)
  ) {
    throw new Error(`Missing required option --${flagName}`);
  }
  return raw;
}

function isFile(filePath) {
  try {
    return statSync(filePath).isFile();
  } catch {
    return false;
  }
}

function findExecutableOnPath(names, pathValue, extraDirs = []) {
  const dirs = [];
  for (const rawEntry of String(pathValue ?? '').split(delimiter)) {
    let dir = rawEntry.trim();
    if (dir.startsWith('"') && dir.endsWith('"')) dir = dir.slice(1, -1);
    if (dir && isAbsolute(dir)) dirs.push(dir);
  }
  for (const extra of extraDirs) {
    if (extra && isAbsolute(extra)) dirs.push(extra);
  }
  for (const dir of dirs) {
    for (const name of names) {
      const candidate = join(dir, name);
      if (isFile(candidate)) return candidate;
    }
  }
  return null;
}

function buildSafeCmdFallback(executable, args, env) {
  if (UNSAFE_CMD_RE.test(executable)) {
    throw new Error(
      `Refusing to execute batch shim with unsafe path characters: ${executable}`,
    );
  }
  for (const arg of args) {
    if (UNSAFE_CMD_RE.test(arg)) {
      throw new Error(
        `Refusing to pass shell-metacharacter argument to Windows batch shim: ${arg}`,
      );
    }
  }
  const comspec =
    env.ComSpec ||
    env.COMSPEC ||
    join(env.SystemRoot || env.SYSTEMROOT || 'C:\\Windows', 'System32', 'cmd.exe');
  const quotedArgs = args
    .map((arg) => {
      if (arg === '' || /[\s(),;=]/.test(arg)) {
        return `"${arg.replace(/(\\+)$/, '$1$1')}"`;
      }
      return arg;
    })
    .join(' ');
  const cmdLine = quotedArgs
    ? `""${executable}" ${quotedArgs}"`
    : `""${executable}""`;
  return {
    file: comspec,
    args: ['/d', '/s', '/v:off', '/c', cmdLine],
    env,
    windowsVerbatimArguments: true,
  };
}

/**
 * Resolve `az` CLI execution cross-platform without shell interpolation.
 * On Windows MSI installs, invokes bundled `..\python.exe -IBm azure.cli`
 * directly with `shell: false` (avoiding cmd.exe completely).
 */
export function resolveAzInvocation(
  args,
  env = process.env,
  platform = process.platform,
) {
  if (platform !== 'win32') {
    return { file: 'az', args, env };
  }
  const pathValue = env.PATH ?? env.Path ?? '';
  const extraDirs = [env.ProgramFiles, env['ProgramFiles(x86)']]
    .filter(Boolean)
    .map((root) => join(root, 'Microsoft SDKs', 'Azure', 'CLI2', 'wbin'));
  const executable = findExecutableOnPath(
    ['az.exe', 'az.cmd', 'az.bat'],
    pathValue,
    extraDirs,
  );
  if (!executable) {
    throw new Error(
      "Azure CLI ('az') was not found on PATH. Install Azure CLI and run 'az login'.",
    );
  }
  const ext = extname(executable).toLowerCase();
  if (ext === '.exe' || ext === '.com') {
    return { file: executable, args, env };
  }
  const bundledPython = join(dirname(executable), '..', 'python.exe');
  if (
    basename(executable).toLowerCase() === 'az.cmd' &&
    basename(dirname(executable)).toLowerCase() === 'wbin' &&
    existsSync(bundledPython)
  ) {
    return {
      file: bundledPython,
      args: ['-IBm', 'azure.cli', ...args],
      env: { ...env, AZ_INSTALLER: 'MSI' },
    };
  }
  return buildSafeCmdFallback(executable, args, env);
}

/**
 * Resolve `npm` CLI execution cross-platform without shell interpolation.
 * On Windows, invokes `process.execPath` with Node's bundled `npm-cli.js`.
 */
export function resolveNpmInvocation(
  args,
  env = process.env,
  platform = process.platform,
  nodeExecPath = process.execPath,
) {
  if (platform !== 'win32') {
    return { file: 'npm', args, env };
  }
  const bundledNpmCli = join(
    dirname(nodeExecPath),
    'node_modules',
    'npm',
    'bin',
    'npm-cli.js',
  );
  if (isFile(bundledNpmCli)) {
    return { file: nodeExecPath, args: [bundledNpmCli, ...args], env };
  }
  const npmExecPath = env.npm_execpath;
  if (
    npmExecPath &&
    basename(npmExecPath).toLowerCase() === 'npm-cli.js' &&
    isFile(npmExecPath)
  ) {
    return { file: nodeExecPath, args: [npmExecPath, ...args], env };
  }
  const pathValue = env.PATH ?? env.Path ?? '';
  const exe = findExecutableOnPath(['npm.exe', 'npm.cmd'], pathValue);
  if (!exe) {
    throw new Error("npm executable was not found on PATH.");
  }
  if (extname(exe).toLowerCase() === '.exe') {
    return { file: exe, args, env };
  }
  return buildSafeCmdFallback(exe, args, env);
}

export function createAzRunner({
  env = process.env,
  platform = process.platform,
} = {}) {
  return function runAz(args, options = {}) {
    const { allowFailure = false, json = false, trim = true } = options;
    const inv = resolveAzInvocation(args, env, platform);
    const res = spawnSync(inv.file, inv.args, {
      encoding: 'utf8',
      shell: false,
      windowsHide: true,
      maxBuffer: 64 * 1024 * 1024,
      env: inv.env,
      ...(inv.windowsVerbatimArguments
        ? { windowsVerbatimArguments: true }
        : {}),
    });
    if (res.error) {
      throw new Error(
        `Azure CLI execution failed (${args.slice(0, 3).join(' ')}): ${res.error.message}`,
      );
    }
    const stdout = res.stdout ?? '';
    const stderr = res.stderr ?? '';
    const ok = res.status === 0;
    if (!ok) {
      if (allowFailure) {
        return { ok: false, status: res.status ?? 1, stdout, stderr };
      }
      const detail = stderr.trim() || stdout.trim();
      throw new Error(
        `az ${args.slice(0, 3).join(' ')} failed (exit ${res.status}): ${detail}`,
      );
    }
    if (json) {
      const value = stdout.trim() ? JSON.parse(stdout) : null;
      return allowFailure ? { ok: true, status: 0, value, stdout, stderr } : value;
    }
    const output = trim ? stdout.trim() : stdout;
    return allowFailure ? { ok: true, status: 0, stdout: output, stderr } : output;
  };
}

export function runNpm(args, { cwd, env = process.env, stdio = 'inherit' } = {}) {
  const inv = resolveNpmInvocation(args, env, process.platform);
  const res = spawnSync(inv.file, inv.args, {
    cwd,
    env: inv.env,
    stdio,
    shell: false,
    windowsHide: true,
    ...(inv.windowsVerbatimArguments
      ? { windowsVerbatimArguments: true }
      : {}),
  });
  if (res.error) {
    throw new Error(`npm ${args.join(' ')} failed: ${res.error.message}`);
  }
  if (res.status !== 0) {
    throw new Error(`npm ${args.join(' ')} failed (exit ${res.status})`);
  }
}

export function runGit(args, { cwd, allowFailure = false } = {}) {
  const res = spawnSync('git', args, {
    cwd,
    encoding: 'utf8',
    shell: false,
    windowsHide: true,
  });
  if (res.error || res.status !== 0) {
    if (allowFailure) return null;
    const detail = res.error?.message || (res.stderr ?? '').trim();
    throw new Error(`git ${args.join(' ')} failed: ${detail}`);
  }
  return (res.stdout ?? '').trim();
}

export function verifySubscriptionTenant(az, subscriptionId, expectedTenantId) {
  const activeTenant = String(
    az([
      'account',
      'show',
      '--subscription',
      subscriptionId,
      '--query',
      'tenantId',
      '-o',
      'tsv',
    ]) ?? '',
  ).trim();
  if (activeTenant.toLowerCase() !== expectedTenantId.toLowerCase()) {
    throw new Error(
      `Subscription ${subscriptionId} belongs to tenant ${activeTenant}, expected ${expectedTenantId}. Run: az login --tenant ${expectedTenantId}`,
    );
  }
  az(['account', 'set', '--subscription', subscriptionId, '-o', 'none']);
  return activeTenant;
}

export async function withTempJsonFile(prefix, payload, fn) {
  const filePath = join(tmpdir(), `${prefix}-${process.pid}-${randomUUID()}.json`);
  writeFileSync(filePath, JSON.stringify(payload, null, 2), 'utf8');
  try {
    return await fn(filePath);
  } finally {
    rmSync(filePath, { force: true });
  }
}

export function defaultSleep(ms) {
  return new Promise((resolvePromise) => setTimeout(resolvePromise, ms));
}

export async function withRetry(
  label,
  action,
  { attempts = 12, delayMs = 10_000, sleep = defaultSleep, log = console.log } = {},
) {
  let lastError;
  for (let i = 1; i <= attempts; i++) {
    try {
      return await action(i);
    } catch (err) {
      lastError = err;
      if (i < attempts) {
        log(`    waiting for ${label} (${i}/${attempts})...`);
        await sleep(delayMs);
      }
    }
  }
  const detail = lastError instanceof Error ? lastError.message : String(lastError);
  throw new Error(`Failed after ${attempts} attempts: ${label} (${detail})`);
}

// Fallback CRC-32 table for Node 20.0-20.14 / 22.0-22.1 (newer Node provides zlib.crc32).
let crcTable = null;
function computeCrc32(buf) {
  if (typeof zlib.crc32 === 'function') return zlib.crc32(buf) >>> 0;
  if (!crcTable) {
    crcTable = new Uint32Array(256);
    for (let i = 0; i < 256; i++) {
      let c = i;
      for (let j = 0; j < 8; j++) {
        c = (c & 1) ? (0xedb88320 ^ (c >>> 1)) : (c >>> 1);
      }
      crcTable[i] = c >>> 0;
    }
  }
  let crc = 0xffffffff;
  for (let i = 0; i < buf.length; i++) {
    crc = crcTable[(crc ^ buf[i]) & 0xff] ^ (crc >>> 8);
  }
  return (crc ^ 0xffffffff) >>> 0;
}

function collectFiles(dirPath, prefix) {
  const results = [];
  function walk(currentDir, relParts) {
    const entries = readdirSync(currentDir, { withFileTypes: true });
    entries.sort((a, b) => a.name.localeCompare(b.name));
    for (const entry of entries) {
      const fullPath = join(currentDir, entry.name);
      const nextParts = [...relParts, entry.name];
      if (entry.isDirectory()) {
        walk(fullPath, nextParts);
      } else if (entry.isFile()) {
        const rel = nextParts.join('/');
        results.push({
          fullPath,
          entryName: prefix ? `${prefix}/${rel}` : rel,
        });
      } else if (entry.isSymbolicLink()) {
        try {
          if (statSync(fullPath).isFile()) {
            const rel = nextParts.join('/');
            results.push({
              fullPath,
              entryName: prefix ? `${prefix}/${rel}` : rel,
            });
          }
        } catch {
          // Skip dangling symlinks.
        }
      }
    }
  }
  walk(dirPath, []);
  return results;
}

function resolveUnixFileMode(filePath, entryName) {
  try {
    const st = statSync(filePath);
    if (process.platform !== 'win32' && (st.mode & 0o111) !== 0) {
      return 0o100755;
    }
  } catch {
    // Fall back to extension heuristic.
  }
  if (/\.(?:sh|node|so(?:\.\d+)*)$/i.test(entryName)) {
    return 0o100755;
  }
  return 0o100644;
}

/**
 * Create a standards-compliant ZIP archive using only Node stdlib (`node:zlib`)
 * with guaranteed POSIX `/` entry paths on Windows, macOS, and Linux.
 *
 * `sources` elements: `{ dir, prefix? }` or `{ file, entry }`.
 */
export function createZipArchive(sources, zipPath) {
  const files = [];
  for (const src of sources) {
    if (src.dir) {
      if (!existsSync(src.dir)) {
        throw new Error(`Missing required directory for zip: ${src.dir}`);
      }
      const cleanPrefix = src.prefix
        ? String(src.prefix).replace(/\\/g, '/').replace(/^\/+|\/+$/g, '')
        : '';
      files.push(...collectFiles(src.dir, cleanPrefix));
    } else if (src.file) {
      if (!existsSync(src.file)) {
        throw new Error(`Missing required file for zip: ${src.file}`);
      }
      const cleanEntry = String(src.entry ?? basename(src.file))
        .split(sep)
        .join('/')
        .replace(/\\/g, '/')
        .replace(/^\/+/, '');
      files.push({ fullPath: src.file, entryName: cleanEntry });
    }
  }

  if (files.length > 0xffff) {
    throw new Error(`ZIP entry count exceeds ZIP32 limit (65535): ${files.length}`);
  }

  const fd = openSync(zipPath, 'w');
  const centralRecords = [];
  let offset = 0;

  try {
    for (const item of files) {
      if (item.entryName.split('/').includes('..') || item.entryName.startsWith('/')) {
        throw new Error(`Unsafe ZIP entry name: ${item.entryName}`);
      }
      const nameBuf = Buffer.from(item.entryName, 'utf8');
      const raw = readFileSync(item.fullPath);
      const crc = computeCrc32(raw);
      const deflated =
        raw.length > 0 ? zlib.deflateRawSync(raw, { level: 1 }) : raw;
      const useDeflate = raw.length > 0 && deflated.length < raw.length;
      const body = useDeflate ? deflated : raw;
      const method = useDeflate ? 8 : 0;

      if (
        offset > 0xffffffff ||
        raw.length > 0xffffffff ||
        body.length > 0xffffffff
      ) {
        throw new Error(`ZIP archive exceeds 4 GiB ZIP32 limit at ${item.entryName}`);
      }

      const localHeader = Buffer.alloc(30);
      localHeader.writeUInt32LE(0x04034b50, 0);
      localHeader.writeUInt16LE(20, 4); // version needed
      localHeader.writeUInt16LE(0x0800, 6); // UTF-8 filename
      localHeader.writeUInt16LE(method, 8);
      localHeader.writeUInt16LE(0, 10); // mod time
      localHeader.writeUInt16LE(0x0021, 12); // mod date 1980-01-01
      localHeader.writeUInt32LE(crc, 14);
      localHeader.writeUInt32LE(body.length, 18);
      localHeader.writeUInt32LE(raw.length, 22);
      localHeader.writeUInt16LE(nameBuf.length, 26);
      localHeader.writeUInt16LE(0, 28); // extra len

      writeSync(fd, localHeader);
      writeSync(fd, nameBuf);
      if (body.length > 0) writeSync(fd, body);

      const unixMode = resolveUnixFileMode(item.fullPath, item.entryName);
      const central = Buffer.alloc(46);
      central.writeUInt32LE(0x02014b50, 0);
      central.writeUInt16LE((3 << 8) | 20, 4); // Unix + ZIP 2.0
      central.writeUInt16LE(20, 6); // version needed
      central.writeUInt16LE(0x0800, 8); // UTF-8 filename
      central.writeUInt16LE(method, 10);
      central.writeUInt16LE(0, 12);
      central.writeUInt16LE(0x0021, 14);
      central.writeUInt32LE(crc, 16);
      central.writeUInt32LE(body.length, 20);
      central.writeUInt32LE(raw.length, 24);
      central.writeUInt16LE(nameBuf.length, 28);
      central.writeUInt16LE(0, 30); // extra len
      central.writeUInt16LE(0, 32); // comment len
      central.writeUInt16LE(0, 34); // disk start
      central.writeUInt16LE(0, 36); // internal attrs
      central.writeUInt32LE((unixMode << 16) >>> 0, 38); // external attrs
      central.writeUInt32LE(offset, 42);

      centralRecords.push(central, nameBuf);
      offset += localHeader.length + nameBuf.length + body.length;
    }

    const centralDirOffset = offset;
    let centralDirSize = 0;
    for (const chunk of centralRecords) {
      writeSync(fd, chunk);
      centralDirSize += chunk.length;
    }

    if (centralDirOffset > 0xffffffff || centralDirSize > 0xffffffff) {
      throw new Error('ZIP central directory exceeds ZIP32 limit');
    }

    const eocd = Buffer.alloc(22);
    eocd.writeUInt32LE(0x06054b50, 0);
    eocd.writeUInt16LE(0, 4);
    eocd.writeUInt16LE(0, 6);
    eocd.writeUInt16LE(files.length, 8);
    eocd.writeUInt16LE(files.length, 10);
    eocd.writeUInt32LE(centralDirSize, 12);
    eocd.writeUInt32LE(centralDirOffset, 16);
    eocd.writeUInt16LE(0, 20);
    writeSync(fd, eocd);

    return {
      fileCount: files.length,
      sizeBytes: centralDirOffset + centralDirSize + eocd.length,
    };
  } finally {
    closeSync(fd);
  }
}
