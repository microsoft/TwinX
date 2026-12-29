// Copyright (c) Microsoft Corporation.
// Licensed under the MIT License.

import { existsSync, readFileSync } from 'node:fs';
import { homedir } from 'node:os';
import { join } from 'node:path';
import { redactDiagnosticText } from './diagnostic-redaction.js';

export const NPM_REGISTRY_ENV = 'TWIN_NPM_REGISTRY';
export const DEFAULT_PUBLIC_NPM_REGISTRY = 'https://registry.npmjs.org/';
export const PERSISTED_NPM_REGISTRY_FILE = 'npm-registry.json';

const SAFE_REGISTRY_URL = /^https?:\/\/[A-Za-z0-9[][A-Za-z0-9._~:/[\]-]*$/;
const DEFAULT_PREFLIGHT_TIMEOUT_MS = 8_000;

export interface ResolveNpmRegistryOptions {
  /** Override the Twin home directory (`~/.twin`) where `npm-registry.json` lives. */
  twinHome?: string;
  /** Working directory checked for a project-level `.npmrc`. */
  cwd?: string;
}

export interface UserNpmRegistryConfig {
  /** Unscoped registry from `npm_config_registry` or `.npmrc` `registry=`. */
  registry?: string;
  /** Scoped registries such as `@github` from `.npmrc` `@github:registry=`. */
  scopedRegistries: Record<string, string>;
  /** True when proxy or custom CA settings are configured (skip direct fetch preflight). */
  hasCustomNetworkConfig: boolean;
  /** True when explicit npm offline mode (`npm_config_offline` or `.npmrc` `offline=true`) is enabled. */
  offline: boolean;
}

export type RegistryPreflightResult =
  | { ok: true; registry: string; skipped?: boolean }
  | { ok: false; registry: string; code: string | null; message: string };

export function validateTwinNpmRegistryUrl(raw: string, label = NPM_REGISTRY_ENV): string {
  const trimmed = raw.trim();
  let parsed: URL;
  try {
    parsed = new URL(trimmed);
  } catch {
    throw new Error(`Invalid ${label} URL: must be an http(s):// URL without credentials, query, or fragment`);
  }
  if (parsed.protocol !== 'http:' && parsed.protocol !== 'https:') {
    throw new Error(`${label} must use http:// or https:// (got ${parsed.protocol})`);
  }
  if (parsed.username || parsed.password) {
    throw new Error(`${label} must not include embedded credentials`);
  }
  if (parsed.search || parsed.hash || !SAFE_REGISTRY_URL.test(parsed.href)) {
    throw new Error(`Invalid ${label} URL: must be an http(s):// URL without credentials, query, or fragment`);
  }
  return parsed.href;
}

function getEnvCaseInsensitive(env: NodeJS.ProcessEnv, target: string): string | undefined {
  if (target in env) return env[target];
  const lower = target.toLowerCase();
  for (const [key, value] of Object.entries(env)) {
    if (key.toLowerCase() === lower) return value;
  }
  return undefined;
}

function resolveEnvHomeDir(env: NodeJS.ProcessEnv): string | undefined {
  const explicit = process.platform === 'win32'
    ? (getEnvCaseInsensitive(env, 'USERPROFILE')?.trim() || getEnvCaseInsensitive(env, 'HOME')?.trim())
    : getEnvCaseInsensitive(env, 'HOME')?.trim();
  if (explicit) return explicit;
  // Avoid leaking the host machine's ~/.twin or ~/.npmrc into unit tests that pass an isolated env object.
  if (env === process.env) {
    try {
      return homedir() || undefined;
    } catch {
      return undefined;
    }
  }
  return undefined;
}

export function persistedNpmRegistryPath(
  env: NodeJS.ProcessEnv = process.env,
  opts?: ResolveNpmRegistryOptions,
): string | undefined {
  const twinHome = opts?.twinHome?.trim() || getEnvCaseInsensitive(env, 'TWIN_HOME')?.trim();
  if (twinHome) return join(twinHome, PERSISTED_NPM_REGISTRY_FILE);
  const home = resolveEnvHomeDir(env);
  return home ? join(home, '.twin', PERSISTED_NPM_REGISTRY_FILE) : undefined;
}

/**
 * Read an optional persisted default npm registry under `~/.twin/npm-registry.json`.
 * Returns `undefined` when absent or malformed so a corrupt file never blocks
 * working user/default npm config.
 */
export function readPersistedNpmRegistry(
  env: NodeJS.ProcessEnv = process.env,
  opts?: ResolveNpmRegistryOptions,
): string | undefined {
  const file = persistedNpmRegistryPath(env, opts);
  if (!file || !existsSync(file)) return undefined;
  try {
    const parsed = JSON.parse(readFileSync(file, 'utf8')) as { defaultNpmRegistry?: unknown };
    if (typeof parsed?.defaultNpmRegistry !== 'string' || !parsed.defaultNpmRegistry.trim()) {
      return undefined;
    }
    return validateTwinNpmRegistryUrl(parsed.defaultNpmRegistry, PERSISTED_NPM_REGISTRY_FILE);
  } catch {
    return undefined;
  }
}

function stripNpmrcInlineComment(raw: string): string {
  const trimmed = raw.trim();
  if (!trimmed) return '';
  const quote = trimmed[0];
  if (quote === '"' || quote === "'") {
    let out = '';
    for (let i = 1; i < trimmed.length; i++) {
      const ch = trimmed[i];
      if (ch === '\\' && i + 1 < trimmed.length) {
        out += trimmed[i + 1];
        i += 1;
        continue;
      }
      if (ch === quote) return out.trim();
      out += ch;
    }
    return trimmed.slice(1).trim();
  }
  let escaped = false;
  for (let i = 0; i < trimmed.length; i++) {
    const ch = trimmed[i];
    if (escaped) {
      escaped = false;
      continue;
    }
    if (ch === '\\') {
      escaped = true;
      continue;
    }
    if (ch === ';' || ch === '#') {
      return trimmed.slice(0, i).trim();
    }
  }
  return trimmed;
}

function parseNpmBoolean(raw: string): boolean | undefined {
  const lower = raw.trim().toLowerCase();
  if (lower === 'true' || lower === '1') return true;
  if (lower === 'false' || lower === '0' || lower === 'null') return false;
  return undefined;
}

interface ParsedNpmrcFile {
  registry?: string;
  scopedRegistries: Record<string, string>;
  hasCustomNetworkConfig: boolean;
  offline?: boolean;
}

function parseNpmrcFile(path: string): ParsedNpmrcFile | null {
  if (!path || !existsSync(path)) return null;
  let content: string;
  try {
    content = readFileSync(path, 'utf8');
  } catch {
    return null;
  }
  // Within a single INI/.npmrc file, npm applies last-value-wins semantics and strips inline `;`/`#` comments.
  let registry: string | undefined;
  const scopedRegistries: Record<string, string> = {};
  const networkSettings: Record<string, string | undefined> = {};
  let offline: boolean | undefined;

  for (const rawLine of content.split(/\r?\n/)) {
    const line = rawLine.replace(/^\uFEFF/, '').trim();
    if (!line || line.startsWith('#') || line.startsWith(';')) continue;
    const eq = line.indexOf('=');
    if (eq < 0) {
      const bareKey = stripNpmrcInlineComment(line);
      if (bareKey === 'offline') offline = true;
      continue;
    }
    if (eq === 0) continue;
    const key = line.slice(0, eq).trim();
    const val = stripNpmrcInlineComment(line.slice(eq + 1));
    if (key === 'registry') {
      if (val) registry = val;
    } else if (/^@[A-Za-z0-9._-]+:registry$/i.test(key)) {
      if (val) {
        const scope = key.slice(0, key.indexOf(':')).toLowerCase();
        scopedRegistries[scope] = val;
      }
    } else if (key === 'offline') {
      const parsed = parseNpmBoolean(val);
      if (parsed !== undefined) offline = parsed;
      else if (val.length > 0) offline = true;
    } else if (key === 'proxy' || key === 'https-proxy' || key === 'cafile' || key === 'ca') {
      const lower = val.toLowerCase();
      networkSettings[key] = !val || lower === 'null' || lower === 'false' ? undefined : val;
    }
  }
  return {
    registry,
    scopedRegistries,
    hasCustomNetworkConfig: Object.values(networkSettings).some(Boolean),
    offline,
  };
}

/**
 * Inspect user/environment npm registry & network configuration without
 * spawning npm or mutating `.npmrc`. Precedence mirrors npm: env > cwd `.npmrc`
 * > user `.npmrc` > global `.npmrc`, with last-value-wins within each file.
 */
export function readUserNpmRegistryConfig(
  env: NodeJS.ProcessEnv = process.env,
  opts?: ResolveNpmRegistryOptions,
): UserNpmRegistryConfig {
  const result: UserNpmRegistryConfig = {
    scopedRegistries: {},
    hasCustomNetworkConfig: false,
    offline: false,
  };
  let resolvedOffline: boolean | undefined;

  const envRegistry = getEnvCaseInsensitive(env, 'npm_config_registry')?.trim();
  if (envRegistry) result.registry = envRegistry;

  const envOffline = getEnvCaseInsensitive(env, 'npm_config_offline');
  if (envOffline !== undefined) {
    const parsed = parseNpmBoolean(envOffline);
    if (parsed !== undefined) resolvedOffline = parsed;
  }

  for (const [key, value] of Object.entries(env)) {
    const trimmed = value?.trim();
    if (!trimmed) continue;
    const lower = key.toLowerCase();
    if (
      lower === 'http_proxy'
      || lower === 'https_proxy'
      || lower === 'all_proxy'
      || lower === 'npm_config_proxy'
      || lower === 'npm_config_https_proxy'
      || lower === 'npm_config_cafile'
      || lower === 'npm_config_ca'
    ) {
      const lowerVal = trimmed.toLowerCase();
      if (lowerVal !== 'null' && lowerVal !== 'false') {
        result.hasCustomNetworkConfig = true;
      }
    }
    const scopedMatch = /^npm_config_(@[a-z0-9._-]+):registry$/i.exec(key);
    if (scopedMatch) {
      const scope = scopedMatch[1].toLowerCase();
      if (!(scope in result.scopedRegistries)) result.scopedRegistries[scope] = trimmed;
    }
  }

  const npmrcFiles: string[] = [];
  if (opts?.cwd) npmrcFiles.push(join(opts.cwd, '.npmrc'));
  const userConfig = getEnvCaseInsensitive(env, 'NPM_CONFIG_USERCONFIG')?.trim();
  if (userConfig) {
    npmrcFiles.push(userConfig);
  } else {
    const home = resolveEnvHomeDir(env);
    if (home) npmrcFiles.push(join(home, '.npmrc'));
  }
  const globalConfig = getEnvCaseInsensitive(env, 'NPM_CONFIG_GLOBALCONFIG')?.trim();
  if (globalConfig) npmrcFiles.push(globalConfig);

  for (const file of npmrcFiles) {
    const parsed = parseNpmrcFile(file);
    if (!parsed) continue;
    if (result.registry === undefined && parsed.registry !== undefined) {
      result.registry = parsed.registry;
    }
    for (const [scope, url] of Object.entries(parsed.scopedRegistries)) {
      if (!(scope in result.scopedRegistries)) result.scopedRegistries[scope] = url;
    }
    if (resolvedOffline === undefined && parsed.offline !== undefined) {
      resolvedOffline = parsed.offline;
    }
    if (parsed.hasCustomNetworkConfig) {
      result.hasCustomNetworkConfig = true;
    }
  }
  result.offline = resolvedOffline === true;
  return result;
}

/**
 * Resolve an optional Twin-scoped npm registry override.
 * Precedence:
 *   1. Explicit `TWIN_NPM_REGISTRY` env var (highest; invalid value throws)
 *   2. Caller's explicit npm config (`npm_config_registry` or `.npmrc` `registry=`) -> returns `undefined`
 *   3. Persisted default (`~/.twin/npm-registry.json`)
 *   4. `undefined` (npm falls back to its built-in public default)
 */
export function resolveTwinNpmRegistry(
  env: NodeJS.ProcessEnv = process.env,
  opts?: ResolveNpmRegistryOptions,
): string | undefined {
  const raw = env[NPM_REGISTRY_ENV]?.trim();
  if (raw) {
    return validateTwinNpmRegistryUrl(raw, NPM_REGISTRY_ENV);
  }
  const userConfig = readUserNpmRegistryConfig(env, opts);
  if (userConfig.registry) return undefined;
  return readPersistedNpmRegistry(env, opts);
}

export function npmRegistryArgs(
  env: NodeJS.ProcessEnv = process.env,
  opts?: ResolveNpmRegistryOptions,
): string[] {
  const registry = resolveTwinNpmRegistry(env, opts);
  return registry ? [`--registry=${registry}`] : [];
}

/**
 * Resolve the effective npm registry URL that npm will contact for a given
 * package (for fast preflight reachability checks). Honors scoped registries
 * in `.npmrc` (e.g. `@github:registry=...`), `TWIN_NPM_REGISTRY`, user
 * `.npmrc`/`npm_config_registry`, and persisted `~/.twin/npm-registry.json`.
 */
export function resolveEffectiveNpmRegistryForPackage(
  packageName: string,
  env: NodeJS.ProcessEnv = process.env,
  opts?: ResolveNpmRegistryOptions,
): { registry: string; skipPreflight: boolean } {
  const twinOverride = resolveTwinNpmRegistry(env, opts);
  const userConfig = readUserNpmRegistryConfig(env, opts);
  const scope = packageName.startsWith('@') && packageName.includes('/')
    ? packageName.slice(0, packageName.indexOf('/')).toLowerCase()
    : undefined;
  const scoped = scope ? userConfig.scopedRegistries[scope] : undefined;
  const raw = scoped ?? twinOverride ?? userConfig.registry ?? DEFAULT_PUBLIC_NPM_REGISTRY;
  let normalized = raw;
  let validHttpUrl = false;
  try {
    const parsed = new URL(raw);
    if ((parsed.protocol === 'http:' || parsed.protocol === 'https:') && !raw.includes('${')) {
      normalized = `${parsed.origin}${parsed.pathname}`;
      validHttpUrl = true;
    }
  } catch {
    validHttpUrl = false;
  }
  return {
    registry: normalized,
    skipPreflight: userConfig.offline || userConfig.hasCustomNetworkConfig || !validHttpUrl,
  };
}

/**
 * Classify deterministic npm/TLS/DNS/connect errors where blind retries against
 * the same registry only hang. Intentionally excludes mid-download `ECONNRESET`
 * so transient transfer drops during `npm install` still keep their existing
 * single retry.
 */
export function isNpmConnectivityError(npmCode: string | null, text: string): boolean {
  const code = npmCode?.toUpperCase() ?? '';
  if (
    code === 'EREGISTRY_UNREACHABLE'
    || code.startsWith('ERR_SSL_')
    || code === 'EPROTO'
    || code === 'ENOTFOUND'
    || code === 'EAI_AGAIN'
    || code === 'ECONNREFUSED'
    || code === 'EHOSTUNREACH'
    || code === 'ENETUNREACH'
    || code === 'UNABLE_TO_VERIFY_LEAF_SIGNATURE'
    || code === 'SELF_SIGNED_CERT_IN_CHAIN'
    || code === 'DEPTH_ZERO_SELF_SIGNED_CERT'
    || code.startsWith('CERT_')
    || code === 'UND_ERR_CONNECT_TIMEOUT'
  ) {
    return true;
  }
  return /\b(?:ERR_SSL_[A-Z0-9_/-]+|ssl\/tls alert handshake failure|tlsv1 alert|EPROTO|UNABLE_TO_VERIFY_LEAF_SIGNATURE|SELF_SIGNED_CERT_IN_CHAIN|DEPTH_ZERO_SELF_SIGNED_CERT|CERT_[A-Z0-9_]+|ENOTFOUND|ECONNREFUSED|EHOSTUNREACH|ENETUNREACH)\b/i.test(text);
}

function collectErrorChain(err: unknown): Array<Error & { code?: string; reason?: string; cause?: unknown; errors?: unknown[] }> {
  const chain: Array<Error & { code?: string; reason?: string; cause?: unknown; errors?: unknown[] }> = [];
  const seen = new Set<unknown>();
  const walk = (node: unknown): void => {
    if (!node || typeof node !== 'object' || seen.has(node)) return;
    seen.add(node);
    const e = node as Error & { code?: string; reason?: string; cause?: unknown; errors?: unknown[] };
    chain.push(e);
    if (e.cause) walk(e.cause);
    if (Array.isArray(e.errors)) {
      for (const child of e.errors) walk(child);
    }
  };
  walk(err);
  return chain;
}

function safeRegistryDisplay(registryUrl: string): string {
  try {
    const parsed = new URL(registryUrl);
    return `${parsed.origin}${parsed.pathname}`;
  } catch {
    return redactDiagnosticText(registryUrl);
  }
}

/**
 * Lightweight, fail-fast reachability probe against the effective npm registry
 * before spawning multi-retry `npm install` / `npm ci`.
 * - Never relaxes TLS verification or bypasses network policies.
 * - Sends no credentials; treats ANY HTTP response (200/401/403/404/405/3xx)
 *   as reachable so authenticated private feeds proceed normally to npm.
 * - Fails fast in seconds on TLS handshake alerts, DNS failures, refused
 *   connections, or connect timeouts.
 */
export async function preflightNpmRegistry(
  registryUrl: string,
  opts: { timeoutMs?: number; fetchImpl?: typeof fetch; skip?: boolean } = {},
): Promise<RegistryPreflightResult> {
  if (opts.skip) return { ok: true, registry: registryUrl, skipped: true };
  const timeoutMs = opts.timeoutMs ?? DEFAULT_PREFLIGHT_TIMEOUT_MS;
  const fetchFn = opts.fetchImpl ?? globalThis.fetch;
  const displayUrl = safeRegistryDisplay(registryUrl);
  try {
    const res = await fetchFn(registryUrl, {
      method: 'HEAD',
      redirect: 'manual',
      signal: AbortSignal.timeout(timeoutMs),
    });
    res.body?.cancel?.().catch(() => {});
    return { ok: true, registry: displayUrl };
  } catch (err) {
    const chain = collectErrorChain(err);
    const code =
      chain.find((e) => typeof e.code === 'string' && e.code.length > 0)?.code
      ?? (chain.some((e) => e.name === 'TimeoutError' || e.name === 'AbortError') ? 'ETIMEDOUT' : null);
    const detailParts: string[] = [];
    for (const e of chain) {
      const part = e.reason?.trim() || e.message?.trim();
      if (!part || part === 'fetch failed') continue;
      if (!detailParts.includes(part)) detailParts.push(part);
    }
    const rawDetail = detailParts.join(': ') || 'connection failed';
    const sanitizedDetail = redactDiagnosticText(rawDetail)
      .replace(/\bnpm_[A-Za-z0-9_-]{8,}\b/g, '[redacted token]')
      .replaceAll('`', "'");
    const codeLabel = code ? `${code}: ` : '';
    const message = `Cannot reach npm registry ${displayUrl} (${codeLabel}${sanitizedDetail})`;
    return {
      ok: false,
      registry: displayUrl,
      code,
      message: message.length > 300 ? message.slice(0, 300).trimEnd() : message,
    };
  }
}
