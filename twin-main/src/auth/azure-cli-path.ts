// Copyright (c) Microsoft Corporation.
// Licensed under the MIT License.

import { execFile, type ExecFileOptions } from 'node:child_process';
import { existsSync, statSync } from 'node:fs';
import { basename, delimiter, dirname, extname, isAbsolute, join } from 'node:path';
import { AzureCliCredential, CredentialUnavailableError, type AccessToken, type GetTokenOptions } from '@azure/identity';
import { getLogger } from '../log.js';

const log = getLogger('auth/az-cli');
const executables = ['az.exe', 'az.cmd', 'az.bat'];
const TOKEN_EXPIRY_BUFFER_MS = 2 * 60_000;
const DEFAULT_AZ_TIMEOUT_MS = 60_000;
const DEFAULT_MSAL_LOCK_MAX_RETRIES = 3;
const DEFAULT_MSAL_LOCK_BASE_DELAY_MS = 150;
const DEFAULT_MSAL_LOCK_MAX_DELAY_MS = 2_000;
const NOT_INSTALLED_ERROR = "Azure CLI could not be found. Please visit https://aka.ms/azure-cli for installation instructions and then, once installed, authenticate to your Azure account using 'az login'.";
const LOGIN_ERROR = "Please run 'az login' from a command prompt to authenticate before using this credential.";
const SCOPE_PATTERN = /^[0-9a-zA-Z-_.:/]+$/;
const TENANT_PATTERN = /^[0-9a-zA-Z-.]+$/;
const UNSAFE_BATCH_PATH = /[\x00-\x1f\x7f%!"\r\n]/;
const MSAL_LOCKFILE_MARKER = /msal_token_cache(?:\.bin)?\.lockfile|msal_extensions[\\/].*cache_lock\.py|_try_to_create_lock_file/i;
const LOCK_CONTENTION_ERROR = /PermissionError|\[Errno 13\]|\[WinError (?:5|32)\]|FileExistsError|Permission denied|Access is denied|being used by another process/i;

export interface MsalLockRetryOptions {
  maxRetries?: number;
  baseDelayMs?: number;
  maxDelayMs?: number;
  sleep?: (ms: number) => Promise<void>;
  random?: () => number;
}

/**
 * Identify transient Windows MSAL token cache lockfile contention
 * (`~/.azure/msal_token_cache.bin.lockfile` / `PermissionError: [Errno 13]`)
 * without matching sign-in failures or unrelated permanent permission errors.
 */
export function isTransientMsalCacheLockError(text: string): boolean {
  if (!text) return false;
  return MSAL_LOCKFILE_MARKER.test(text) && LOCK_CONTENTION_ERROR.test(text);
}

export interface AzureCliCredentialOptions {
  tenantId?: string;
  processTimeoutInMs?: number;
}

export interface AzureCliTokenCredential {
  readonly tenantId?: string;
  getToken(scopes: string | string[], options?: GetTokenOptions): Promise<AccessToken>;
}

export interface WindowsAzInvocation {
  file: string;
  args: string[];
  options: ExecFileOptions & { encoding: 'utf8'; windowsHide: true };
}

type ExecAzResult = { stdout: string; stderr: string; error: NodeJS.ErrnoException | null };
type ExecAzRunner = (invocation: WindowsAzInvocation) => Promise<ExecAzResult>;

const tokenCache = new Map<string, AccessToken>();
const inFlight = new Map<string, Promise<AccessToken>>();
let cacheGeneration = 0;

function cacheKey(scope: string, tenantId?: string): string {
  return `${(tenantId ?? '').toLowerCase()}\0${scope}`;
}

function defaultWindowsCwd(env: NodeJS.ProcessEnv = process.env): string {
  return env.SystemRoot || env.SYSTEMROOT || 'C:\\Windows';
}

function isFile(filePath: string): boolean {
  try {
    return statSync(filePath).isFile();
  } catch {
    return false;
  }
}

export function resolveAzureCliExecutable(pathValue: string): string | null {
  for (const rawEntry of pathValue.split(delimiter)) {
    let dir = rawEntry.trim();
    if (dir.startsWith('"') && dir.endsWith('"')) dir = dir.slice(1, -1);
    if (!dir || !isAbsolute(dir)) continue;
    for (const exe of executables) {
      const candidate = join(dir, exe);
      if (isFile(candidate)) return candidate;
    }
  }
  return null;
}

function recoverAzureCliPath(): boolean {
  if (process.platform !== 'win32') return false;
  const current = process.env.PATH ?? process.env.Path ?? '';
  if (resolveAzureCliExecutable(current)) return false;

  for (const root of [process.env.ProgramFiles, process.env['ProgramFiles(x86)']]) {
    if (!root) continue;
    const dir = join(root, 'Microsoft SDKs', 'Azure', 'CLI2', 'wbin');
    if (!resolveAzureCliExecutable(dir)) continue;
    process.env.PATH = current ? `${current}${delimiter}${dir}` : dir;
    log.info('Azure CLI found outside inherited PATH', { dir });
    return true;
  }
  return false;
}

/**
 * Build a Windows-hidden `execFile` invocation for `az`.
 * Standard Azure CLI MSI installs invoke bundled `..\python.exe -IBm azure.cli`
 * directly without spawning `cmd.exe`; other `.cmd`/`.bat` shims run through
 * `cmd.exe` with `windowsHide: true` so no console window is ever allocated.
 */
export function buildWindowsAzInvocation(
  executable: string,
  args: string[],
  env: NodeJS.ProcessEnv = process.env,
  timeout?: number,
): WindowsAzInvocation {
  const cwd = defaultWindowsCwd(env);
  const ext = extname(executable).toLowerCase();
  const baseOptions = {
    cwd,
    encoding: 'utf8' as const,
    windowsHide: true as const,
    maxBuffer: 1024 * 1024,
    ...(env !== process.env ? { env } : {}),
    ...(timeout !== undefined ? { timeout } : {}),
  };

  if (ext === '.exe' || ext === '.com') {
    return { file: executable, args, options: baseOptions };
  }

  if (ext === '.cmd' || ext === '.bat') {
    const bundledPython = join(dirname(executable), '..', 'python.exe');
    if (
      basename(executable).toLowerCase() === 'az.cmd' &&
      basename(dirname(executable)).toLowerCase() === 'wbin' &&
      existsSync(bundledPython)
    ) {
      return {
        file: bundledPython,
        args: ['-IBm', 'azure.cli', ...args],
        options: { ...baseOptions, env: { ...env, AZ_INSTALLER: 'MSI' } },
      };
    }

    if (UNSAFE_BATCH_PATH.test(executable)) {
      throw new CredentialUnavailableError(`Azure CLI batch path cannot be executed safely: ${executable}`);
    }
    const comspec = env.ComSpec || env.COMSPEC || join(cwd, 'System32', 'cmd.exe');
    return {
      file: comspec,
      args: ['/d', '/s', '/v:off', '/c', `""${executable}" ${args.join(' ')}"`],
      options: { ...baseOptions, windowsVerbatimArguments: true },
    };
  }

  throw new CredentialUnavailableError(`Unsupported Azure CLI executable: ${executable}`);
}

const defaultExecAz: ExecAzRunner = (invocation) =>
  new Promise((resolve) => {
    execFile(invocation.file, invocation.args, invocation.options, (error, stdout, stderr) => {
      resolve({
        stdout: typeof stdout === 'string' ? stdout : String(stdout ?? ''),
        stderr: typeof stderr === 'string' ? stderr : String(stderr ?? ''),
        error: error as NodeJS.ErrnoException | null,
      });
    });
  });

function parseAzureCliTokenResponse(rawResponse: string): AccessToken {
  const response = JSON.parse(rawResponse) as {
    accessToken?: unknown;
    expires_on?: unknown;
    expiresOn?: unknown;
  };
  if (typeof response.accessToken !== 'string' || !response.accessToken) {
    throw new CredentialUnavailableError('Unexpected response from Azure CLI when getting token: missing accessToken.');
  }
  const expiresOnSeconds = Number.parseInt(String(response.expires_on ?? ''), 10);
  if (!Number.isNaN(expiresOnSeconds)) {
    return { token: response.accessToken, expiresOnTimestamp: expiresOnSeconds * 1000, tokenType: 'Bearer' };
  }
  const expiresOnTimestamp = new Date(String(response.expiresOn ?? '')).getTime();
  if (Number.isNaN(expiresOnTimestamp)) {
    throw new CredentialUnavailableError(
      `Unexpected response from Azure CLI when getting token. Expected "expiresOn" to be a RFC3339 date string. Got: "${String(response.expiresOn)}"`,
    );
  }
  return { token: response.accessToken, expiresOnTimestamp, tokenType: 'Bearer' };
}

function checkClaimsAndInputs(scope: string, tenantId: string | undefined, options?: GetTokenOptions): void {
  const claims = options?.claims?.trim();
  if (claims) {
    const encodedClaims = Buffer.from(claims, 'utf8').toString('base64');
    const tenantPart = options?.tenantId ? ` --tenant ${options.tenantId}` : '';
    throw new CredentialUnavailableError(
      `This credential doesn't support claims challenges. To authenticate with the required claims, please run the following command: az login --claims-challenge ${encodedClaims} --scope ${scope}${tenantPart}`,
    );
  }
  if (!SCOPE_PATTERN.test(scope)) {
    throw new Error('Invalid scope was specified by the user or calling client');
  }
  if (tenantId && !TENANT_PATTERN.test(tenantId)) {
    throw new Error('Invalid tenant id provided.');
  }
}

async function sleepWithAbort(
  ms: number,
  signal?: AbortSignal,
  sleepFn?: (ms: number) => Promise<void>,
): Promise<void> {
  if (signal?.aborted) throw abortError(signal);
  if (sleepFn) {
    await raceAbort(sleepFn(ms), signal);
    return;
  }
  await new Promise<void>((resolve, reject) => {
    const onAbort = () => {
      clearTimeout(timer);
      reject(abortError(signal!));
    };
    const timer = setTimeout(() => {
      signal?.removeEventListener('abort', onAbort);
      resolve();
    }, ms);
    timer.unref();
    signal?.addEventListener('abort', onAbort, { once: true });
  });
}

export async function fetchAzureCliTokenWindows(
  scope: string,
  tenantId: string | undefined,
  options: GetTokenOptions | undefined,
  timeout?: number,
  runner: ExecAzRunner = defaultExecAz,
  env: NodeJS.ProcessEnv = process.env,
  retryOptions?: MsalLockRetryOptions,
): Promise<AccessToken> {
  checkClaimsAndInputs(scope, tenantId, options);
  const pathValue = env.PATH ?? env.Path ?? '';
  const executable = resolveAzureCliExecutable(pathValue);
  if (!executable) {
    throw new CredentialUnavailableError(NOT_INSTALLED_ERROR);
  }
  const resource = scope.replace(/\/\.default$/, '');
  const args = ['account', 'get-access-token', '--output', 'json', '--resource', resource];
  if (tenantId) args.push('--tenant', tenantId);

  const invocation = buildWindowsAzInvocation(executable, args, env, timeout ?? DEFAULT_AZ_TIMEOUT_MS);
  const maxRetries = Math.max(0, retryOptions?.maxRetries ?? DEFAULT_MSAL_LOCK_MAX_RETRIES);
  const baseDelayMs = Math.max(0, retryOptions?.baseDelayMs ?? DEFAULT_MSAL_LOCK_BASE_DELAY_MS);
  const maxDelayMs = Math.max(baseDelayMs, retryOptions?.maxDelayMs ?? DEFAULT_MSAL_LOCK_MAX_DELAY_MS);
  const random = retryOptions?.random ?? Math.random;
  const signal = options?.abortSignal as AbortSignal | undefined;

  for (let attempt = 0; ; attempt++) {
    if (signal?.aborted) throw abortError(signal);
    const { stdout, stderr, error } = await runner(invocation);

    const isNotInstallError =
      error?.code === 'ENOENT' ||
      /az:.*not found/.test(stderr) ||
      stderr.startsWith("'az' is not recognized");
    if (isNotInstallError) throw new CredentialUnavailableError(NOT_INSTALLED_ERROR);

    const isLoginError = /az login/.test(stderr) && !/az login --scope/.test(stderr);
    if (isLoginError) throw new CredentialUnavailableError(LOGIN_ERROR);

    try {
      return parseAzureCliTokenResponse(stdout);
    } catch (parseErr) {
      const failureText = stderr.trim() || error?.message || '';
      if (attempt < maxRetries && isTransientMsalCacheLockError(failureText)) {
        const exp = Math.min(maxDelayMs, baseDelayMs * (2 ** attempt));
        const jitter = Math.floor(random() * baseDelayMs);
        const delayMs = Math.min(maxDelayMs, exp + jitter);
        log.warn('Transient Azure CLI MSAL cache lock contention; retrying', {
          scope,
          attempt: attempt + 1,
          maxRetries,
          delayMs,
        });
        await sleepWithAbort(delayMs, signal, retryOptions?.sleep);
        continue;
      }
      if (stderr.trim()) throw new CredentialUnavailableError(stderr.trim());
      if (error) throw new CredentialUnavailableError(error.message || 'Unknown error while trying to retrieve the access token');
      if (parseErr instanceof CredentialUnavailableError) throw parseErr;
      throw new CredentialUnavailableError(parseErr instanceof Error ? parseErr.message : String(parseErr));
    }
  }
}

function abortError(signal: AbortSignal): Error {
  const reason = (signal as { reason?: unknown }).reason;
  if (reason instanceof Error) return reason;
  const err = new Error('The operation was aborted.');
  err.name = 'AbortError';
  return err;
}

function raceAbort<T>(promise: Promise<T>, signal?: AbortSignal): Promise<T> {
  if (!signal) return promise;
  if (signal.aborted) return Promise.reject(abortError(signal));
  return new Promise<T>((resolve, reject) => {
    const onAbort = () => reject(abortError(signal));
    signal.addEventListener('abort', onAbort, { once: true });
    promise.then(
      (value) => { signal.removeEventListener('abort', onAbort); resolve(value); },
      (err) => { signal.removeEventListener('abort', onAbort); reject(err); },
    );
  });
}

/** Drop a cached Azure CLI token (for example after a 401 / INVALID_TOKEN rejection). */
export function invalidateAzureCliToken(scope: string, tenantId?: string): void {
  const key = cacheKey(scope, tenantId);
  tokenCache.delete(key);
  inFlight.delete(key);
  cacheGeneration++;
}

/** Clear all cached Azure CLI tokens in this process. */
export function clearAzureCliTokenCache(): void {
  tokenCache.clear();
  inFlight.clear();
  cacheGeneration++;
}

/**
 * Create an Azure CLI token credential that hides Windows console allocation
 * (`windowsHide: true`) and shares an in-memory token cache keyed by
 * `(scope, tenantId)` across Twin callers.
 */
export function createAzureCliCredential(
  options?: AzureCliCredentialOptions,
  deps?: {
    platform?: NodeJS.Platform;
    runner?: ExecAzRunner;
    env?: NodeJS.ProcessEnv;
    fallbackCredential?: Pick<AzureCliCredential, 'getToken'>;
    retryOptions?: MsalLockRetryOptions;
  },
): AzureCliTokenCredential {
  if (options?.tenantId && !TENANT_PATTERN.test(options.tenantId)) {
    throw new Error('Invalid tenant id provided.');
  }
  const platform = deps?.platform ?? process.platform;
  const fallback = platform === 'win32'
    ? null
    : (deps?.fallbackCredential ?? new AzureCliCredential(options));

  return {
    tenantId: options?.tenantId,
    async getToken(scopes, getTokenOptions) {
      const scope = typeof scopes === 'string' ? scopes : scopes[0];
      const tenantId = getTokenOptions?.tenantId ?? options?.tenantId;
      const signal = getTokenOptions?.abortSignal as AbortSignal | undefined;
      if (signal?.aborted) throw abortError(signal);

      const useCache = !getTokenOptions?.claims?.trim();
      const key = cacheKey(scope, tenantId);
      if (useCache) {
        const cached = tokenCache.get(key);
        if (cached && cached.expiresOnTimestamp - Date.now() > TOKEN_EXPIRY_BUFFER_MS) {
          return cached;
        }
        const pending = inFlight.get(key);
        if (pending) return raceAbort(pending, signal);
      }

      const gen = cacheGeneration;
      const winOptions = useCache && getTokenOptions?.abortSignal
        ? { ...getTokenOptions, abortSignal: undefined }
        : getTokenOptions;
      let fetchPromise!: Promise<AccessToken>;
      fetchPromise = (async () => {
        try {
          const token = platform === 'win32'
            ? await fetchAzureCliTokenWindows(scope, tenantId, winOptions, options?.processTimeoutInMs, deps?.runner, deps?.env, deps?.retryOptions)
            : await fallback!.getToken(scope, getTokenOptions);
          if (useCache && gen === cacheGeneration && token && token.expiresOnTimestamp - Date.now() > TOKEN_EXPIRY_BUFFER_MS) {
            tokenCache.set(key, token);
          }
          return token;
        } finally {
          if (inFlight.get(key) === fetchPromise) inFlight.delete(key);
        }
      })();

      if (useCache) inFlight.set(key, fetchPromise);

      return raceAbort(fetchPromise, signal);
    },
  };
}

/** Retry only the SDK's executable-not-found failure, never login or permission failures. */
export async function getAzureCliToken(
  credential: Pick<AzureCliCredential, 'getToken'>,
  scope: string,
  options?: Parameters<AzureCliCredential['getToken']>[1],
): ReturnType<AzureCliCredential['getToken']> {
  const pathBefore = process.env.PATH ?? process.env.Path ?? '';
  try {
    return await credential.getToken(scope, options);
  } catch (err) {
    if (!(err instanceof Error && err.message.includes('Azure CLI could not be found'))) throw err;
    const inheritedPath = process.env.PATH ?? process.env.Path ?? '';
    const recoveredConcurrently = inheritedPath !== pathBefore && resolveAzureCliExecutable(inheritedPath) !== null;
    if (!recoveredConcurrently) {
      log.warn('Azure CLI executable unavailable', {
        scope, error: err.message, inheritedPath,
        programFiles: process.env.ProgramFiles,
        programFilesX86: process.env['ProgramFiles(x86)'],
      });
      if (!recoverAzureCliPath()) {
        log.warn('Azure CLI path recovery failed', { scope });
        throw err;
      }
    }
    return credential.getToken(scope, options);
  }
}
