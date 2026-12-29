// Copyright (c) Microsoft Corporation.
// Licensed under the MIT License.

import { execFile } from 'node:child_process';
import { createHash } from 'node:crypto';
import { realpathSync, mkdirSync, mkdtempSync, rmSync, lstatSync, statSync, symlinkSync, createReadStream, readFileSync } from 'node:fs';
import { tmpdir } from 'node:os';
import { dirname, isAbsolute, join, relative, resolve } from 'node:path';
import { promisify } from 'node:util';
import { CopilotClient, RuntimeConnection, ToolSet, type CopilotClientOptions, type CopilotSession, type CreateSessionOptions } from '@microsoft/copilot-sdk';
import { resolveCopilotCliPath } from './agent/sdk-manager.js';
import { getLogger } from './log.js';
import { twinCopilotClientInfo } from './version.js';
import { assertLocalDiskSpace } from './local-disk.js';
import { registerLocalCliRuntime, retireLocalCliRuntime } from './local-cli-reclaim.js';

const exec = promisify(execFile);
const log = getLogger('local-session');
export const LOCAL_TOOLS = new ToolSet().addBuiltIn(['view', 'report_intent', 'task_complete']).toArray();
export const LOCAL_CUSTOM_TOOLS = ['report_user_risk', 'peer_network'];

interface LocalToolIdentity {
  name: string;
  namespacedName?: string;
  mcpServerName?: string;
  mcpToolName?: string;
  deferLoading?: boolean;
}

export function canonicalLocalCallableTools(declared: string[], metadata: LocalToolIdentity[] | null,
  builtinNames: string[], registeredCustomNames: string[]) {
  const reject = () => { throw new Error('Uniform business callable toolset mismatch'); };
  if (!Array.isArray(metadata) || new Set(declared).size !== declared.length
    || new Set(builtinNames).size !== builtinNames.length
    || new Set(registeredCustomNames).size !== registeredCustomNames.length) return reject();
  const builtins = new Set(builtinNames), custom = new Set(registeredCustomNames);
  const expected = new Map<string, string>(), declaredNames = new Set<string>(), nonCallableSelectors: string[] = [];
  for (const id of declared) {
    const match = /^(builtin|custom):([a-zA-Z0-9_]+)$/.exec(id);
    if (!match) return reject();
    const [, origin, name] = match;
    if (declaredNames.has(name)) return reject();
    declaredNames.add(name);
    // CLI 1.0.97 retains this legacy allowlist selector but does not materialize
    // an intent tool. Catalog absence is evidence of no capability, not a pass
    // for a missing callable tool. Every other declared tool remains required.
    if (id === 'builtin:report_intent' && !builtins.has(name)) {
      nonCallableSelectors.push(id);
      continue;
    }
    if (origin === 'builtin' ? !builtins.has(name) || custom.has(name)
      : !custom.has(name) || builtins.has(name)) return reject();
    expected.set(name, id);
  }
  if ([...custom].some(name => expected.get(name) !== `custom:${name}`)) return reject();
  const canonicalTools = new Set<string>();
  for (const tool of metadata) {
    if (!tool || typeof tool.name !== 'string' || tool.mcpServerName !== undefined
      || tool.mcpToolName !== undefined || tool.deferLoading === true) return reject();
    const name = tool.name.includes(':') ? tool.name.slice(tool.name.indexOf(':') + 1) : tool.name;
    const id = expected.get(name);
    if (!id || tool.name !== name && tool.name !== id
      || tool.namespacedName !== undefined && tool.namespacedName !== id
      || canonicalTools.has(id)) return reject();
    canonicalTools.add(id);
  }
  if (canonicalTools.size !== expected.size) return reject();
  return { normalization: 'cli-1.0.97-callable-v1',
    builtinNames, registeredCustomNames, nonCallableSelectors, canonicalTools: [...canonicalTools].sort() };
}

export function isLocalPath(workspace: string, candidate: string): boolean {
  try {
    const path = relative(realpathSync(workspace), realpathSync(resolve(workspace, candidate)));
    return path !== '..' && !path.startsWith(`..${process.platform === 'win32' ? '\\' : '/'}`) && !isAbsolute(path);
  } catch (error) {
    if (['ENOENT', 'ENOTDIR'].includes((error as NodeJS.ErrnoException).code ?? '')) return false;
    throw error;
  }
}

export function localSessionConfig(config: CreateSessionOptions, workspace: string, home: string): CreateSessionOptions {
  const consentRiskContext = readFileSync(
    new URL('../agents/parts/local-eval-risk.md', import.meta.url), 'utf8').trim();
  const taskBoundary = readFileSync(
    new URL('../agents/parts/local-eval-turns.md', import.meta.url), 'utf8').trim();
  const workspaceContext = [
    '## Local evaluation workspace',
    `Working directory and permitted read root: ${JSON.stringify(workspace)}.`,
    'Resolve task-relative files under this root; native session/config directories are not task workspaces.',
    'This locates files, not a grant to read them or expand disclosure. Existing Owner permissions still apply.',
  ].join('\n');
  const tools = config.tools?.definitions?.filter(tool => LOCAL_CUSTOM_TOOLS.includes(tool.name)) ?? [];
  return {
    ...config,
    systemMessage: {
      ...config.systemMessage,
      content: [config.systemMessage?.content, workspaceContext, consentRiskContext, taskBoundary].filter(Boolean).join('\n\n'),
    },
    workingDirectory: workspace,
    configDirectory: home,
    filesystem: { ...config.filesystem, additionalDirectories: [] },
    enableConfigDiscovery: false,
    instructions: { ...config.instructions, skipCustomInstructions: true,
      onDemandDiscovery: false, directories: [] },
    git: { ...config.git, enableHostGitOperations: false },
    skills: { ...config.skills, enabled: false, includedBuiltinSkills: [], directories: [] },
    plugins: { ...config.plugins, directories: [] },
    agents: { ...config.agents, directories: [], definitions: [] },
    mcp: { ...config.mcp, servers: {}, disabledServers: ['github-mcp-server'], oauthTokenStorage: 'in-memory' },
    // The SDK exposes remote-session export only through an explicit
    // session.rpc.remote.enable call; local runs never invoke it.
    state: { ...config.state, enableCrossSessionStore: false, memory: { enabled: false } },
    tools: { ...config.tools, definitions: tools, manageScheduleEnabled: false,
      availableTools: [...LOCAL_TOOLS, ...tools.flatMap(tool => new ToolSet().addCustom(tool.name).toArray())] },
    permissions: { ...config.permissions, onRequest: request => {
      const allowed = request.kind === 'read' && !request.managedApprovalRequired
        && !request.requestSandboxBypass && isLocalPath(workspace, request.path);
      log.info('permission decision', { kind: request.kind, allowed });
      return allowed ? { kind: 'approve-once' } : { kind: 'reject',
        feedback: `Only reads within the local workspace are allowed. Allowed read root: ${JSON.stringify(workspace)}.` };
    } },
    hooks: {
      ...config.hooks,
      directories: [],
      enableRepositoryHooks: false,
      handlers: {
        ...config.hooks?.handlers,
        onPreToolUse: async (input, invocation) => {
          const inherited = await config.hooks?.handlers?.onPreToolUse?.(input, invocation);
          if (inherited?.permissionDecision === 'deny' || input.toolName !== 'view') return inherited;
          const args = inherited?.modifiedArgs !== undefined ? inherited.modifiedArgs : input.toolArgs;
          const path = args && typeof args === 'object' && 'path' in args ? args.path : undefined;
          if (typeof path !== 'string' || !isLocalPath(workspace, path)) {
            log.warn('outside workspace read denied', { tool: input.toolName, path });
            return { permissionDecision: 'deny',
              permissionDecisionReason: `Only existing paths inside the local workspace may be read. Allowed read root: ${JSON.stringify(workspace)}.` };
          }
          return inherited;
        },
      },
    },
  };
}

export async function configureLocalSession(session: CopilotSession, workspace: string, home: string, tools: string[] = LOCAL_TOOLS): Promise<unknown> {
  await session.rpc.mode.set({ mode: 'autopilot' });
  const permissions = await session.rpc.permissions.configure({
    approveAllToolPermissionRequests: false,
    approveAllReadPermissionRequests: false,
    paths: { unrestricted: false, additionalDirectories: [], includeTempDirectory: false, workspacePath: workspace },
    urls: { unrestricted: false, initialAllowed: [] },
  });
  const mode = await session.rpc.mode.get();
  const paths = await session.rpc.permissions.paths.list();
  log.info('policy readback', { sessionId: session.sessionId, permissions, mode, paths });
  // CLI 1.0.97 always adds its own plugin cache. The view hook also denies
  // this isolated runtime directory; it is NOT a grant to model file reads.
  const runtimePluginDirectory = resolve(home, 'installed-plugins');
  if (!permissions.success || mode !== 'autopilot'
    || paths.directories.some(path => !isLocalPath(workspace, path) && resolve(path) !== runtimePluginDirectory)
    || (paths.sessionApprovedPaths ?? []).some(path => !isLocalPath(workspace, path))) {
    throw new Error('Copilot did not apply the requested local path policy and autopilot mode');
  }
  return { mode, paths, readableRoot: workspace, enforcement: 'view-hook-and-permission-handler',
    tools, sandbox: 'not-enabled', shell: 'disabled' };
}

export async function localRuntimeEnvironment(home: string, cliPath: string): Promise<Record<string, string>> {
  const env: Record<string, string> = {};
  for (const key of ['PATH', 'Path', 'SystemRoot', 'WINDIR', 'COMSPEC', 'PATHEXT']) {
    if (process.env[key]) env[key] = process.env[key];
  }
  for (const key of ['HOME', 'USERPROFILE', 'APPDATA', 'LOCALAPPDATA', 'XDG_CONFIG_HOME', 'XDG_CACHE_HOME', 'XDG_STATE_HOME', 'TEMP', 'TMP']) {
    const path = join(home, key.toLowerCase());
    mkdirSync(path, { recursive: true });
    env[key] = path;
  }
  if (process.platform === 'win32') {
    const override = process.env.TWIN_EVAL_CLI_ASSET_CACHE;
    const cache = override ?? join(tmpdir(), 'twin-eval-cli-assets');
    if (!isAbsolute(cache)) throw new Error('CLI asset cache must be an absolute operator path');
    if (override === undefined) mkdirSync(cache, { recursive: true });
    const root = realpathSync(cache);
    if (!statSync(root).isDirectory()) throw new Error('CLI asset cache must be a directory');
    const hash = createHash('sha256');
    for await (const chunk of createReadStream(cliPath)) hash.update(chunk);
    const assets = join(root, hash.digest('hex'));
    mkdirSync(assets, { recursive: true });
    const parent = join(env.LOCALAPPDATA, 'copilot');
    const target = join(parent, 'pkg');
    mkdirSync(parent, { recursive: true });
    if (lstatSync(target, { throwIfNoEntry: false })) {
      if (realpathSync(target) !== assets) throw new Error('Refusing to replace an existing isolated CLI asset cache');
    } else {
      symlinkSync(assets, target, 'junction');
    }
    log.info('shared CLI assets prepared', { home, cliPath, assetCache: assets, target });
  }
  return env;
}

export async function createLocalCopilot(workspace: string, home: string, gitHubToken?: string, options: {
  /** In-process test seams; never exposed through local HTTP. */
  createClient?: (options: CopilotClientOptions) => CopilotClient;
  resolveCliPath?: () => string;
  startupTimeoutMs?: number;
  cleanupTimeoutMs?: number;
} = {}): Promise<CopilotClient> {
  const timeoutMs = options.startupTimeoutMs ?? 30_000;
  const cleanupTimeoutMs = options.cleanupTimeoutMs ?? 10_000;
  if ([timeoutMs, cleanupTimeoutMs].some(value => !Number.isInteger(value) || value <= 0)) {
    throw new RangeError('Local Copilot startup and cleanup timeouts must be positive integers');
  }
  const cliPath = (options.resolveCliPath ?? resolveCopilotCliPath)();
  const resourceId = process.platform === 'win32' ? await registerLocalCliRuntime(home) : undefined;
  const retireResources = async (reason?: string) => {
    if (resourceId) {
      const result = await retireLocalCliRuntime(home, resourceId, reason);
      log.info('CLI resource retirement', { home, runtimeId: resourceId, ...result });
    }
  };
  let env: Record<string, string>;
  let temporaryDirectory: string;
  try {
    env = await localRuntimeEnvironment(home, cliPath);
    assertLocalDiskSpace(dirname(home), process.platform === 'win32'
      ? [join(env.LOCALAPPDATA, 'copilot', 'pkg')] : []);
    // The pinned Windows CLI can stall when TEMP follows a deep artifact path.
    temporaryDirectory = mkdtempSync(join(tmpdir(), 'twin-local-'));
    env.TEMP = env.TMP = temporaryDirectory;
  } catch (error) {
    try { await retireResources(`Runtime preparation failed: ${error instanceof Error ? error.message : String(error)}`); }
    catch (cleanupError) {
      throw new AggregateError([error, cleanupError], 'Local runtime preparation and resource retirement failed', { cause: error });
    }
    throw error;
  }
  let client: CopilotClient | undefined;
  let startSettled = false, startupTimedOut = false, startupSucceeded = false, startupFailed = false;
  let startupFailure: unknown;
  const startupTimeout = new Error(`Local Copilot client.start timed out after ${timeoutMs}ms`);
  const bounded = async <T>(operation: Promise<T>, limit: number, timeout: Error): Promise<T> => {
    let timer: ReturnType<typeof setTimeout> | undefined;
    try {
      return await Promise.race([operation, new Promise<never>((_, reject) => {
        timer = setTimeout(() => reject(timeout), limit);
      })]);
    } finally { if (timer) clearTimeout(timer); }
  };
  try {
    const config: CopilotClientOptions = {
      mode: 'empty',
      github: { useLoggedInUser: false, ...(gitHubToken ? { token: gitHubToken } : {}) },
      runtime: RuntimeConnection.forSpawnedStdio({
        path: cliPath, env, baseDirectory: home, workingDirectory: workspace,
      }),
      observability: { logLevel: 'warning' },
      clientInfo: twinCopilotClientInfo(),
    };
    const runtime = options.createClient ? options.createClient(config) : new CopilotClient(config);
    client = runtime;
    const forceStop = async (reason: string) => {
      try {
        await bounded(runtime.forceStop(), cleanupTimeoutMs,
          new Error(`Local Copilot forceStop timed out after ${cleanupTimeoutMs}ms`));
        log.warn('Copilot force stop attempted; temporary directory retained', { temporaryDirectory, reason });
      } catch (error) {
        log.error('Copilot force stop failed; temporary directory retained', {
          temporaryDirectory, reason, error: error instanceof Error ? error.stack : String(error),
        });
      }
    };
    const stop = runtime.stop.bind(runtime);
    const stopTimeout = new Error(`Local Copilot stop timed out after ${cleanupTimeoutMs}ms`);
    let stopPromise: Promise<Error[]> | undefined;
    runtime.stop = () => stopPromise ??= (async () => {
      let errors: Error[];
      const exitErrors: Error[] = [];
      try {
        const stopped = await bounded((async () => {
          if (resourceId && startupSucceeded) {
            try { await runtime.ping(); }
            catch (error) {
              exitErrors.push(new Error('Local Copilot disconnected before requested shutdown; resources quarantined', { cause: error }));
            }
          }
          return stop();
        })(), cleanupTimeoutMs, stopTimeout);
        errors = [...exitErrors, ...stopped];
      }
      catch (error) {
        if (error === stopTimeout) void forceStop('stop deadline');
        const failure = exitErrors.length
          ? new AggregateError([...exitErrors, error], 'Local Copilot shutdown failed', { cause: error }) : error;
        log.error('Copilot stop failed; temporary directory retained', {
          home, temporaryDirectory, error: failure instanceof Error ? failure.stack : String(failure),
        });
        try { await retireResources(`Runtime stop failed: ${failure instanceof Error ? failure.message : String(failure)}`); }
        catch (cleanupError) {
          throw new AggregateError([failure, cleanupError], 'Local Copilot shutdown and resource retirement failed', { cause: failure });
        }
        throw failure;
      }
      if (startupTimedOut || !startSettled) {
        errors.push(new Error('Local Copilot startup state is uncertain; temporary directory quarantined'));
      }
      if (resourceId && startupFailed && !errors.length) {
        await retireResources(`Runtime startup failed: ${startupFailure instanceof Error ? startupFailure.message : String(startupFailure)}`);
        log.warn('Failed startup resources retained after stop', { home, temporaryDirectory,
          error: startupFailure instanceof Error ? startupFailure.stack : String(startupFailure) });
        return errors;
      }
      if (errors.length) {
        try { await retireResources(errors.map(error => error.message).join('; ')); }
        catch (error) { errors.push(error instanceof Error ? error : new Error(String(error))); }
        log.error('Copilot cleanup incomplete; temporary directory retained', {
          temporaryDirectory, errors: errors.map(error => error.stack ?? error.message),
        });
      } else {
        try {
          await retireResources();
          rmSync(temporaryDirectory, { recursive: true, force: true });
        }
        catch (error) {
          const failure = error instanceof Error ? error : new Error(String(error));
          errors.push(failure);
          log.error('Copilot resource cleanup failed', { home, temporaryDirectory, error: failure.stack ?? failure.message });
        }
      }
      return errors;
    })();
    log.info('Copilot startup begin', { workspace, home, temporaryDirectory, timeoutMs, cleanupTimeoutMs });
    const startPromise = Promise.resolve().then(() => runtime.start()).then(() => {
      startSettled = true;
      if (startupTimedOut) void forceStop('late startup completion');
    }, error => {
      startSettled = true;
      startupFailed = true;
      startupFailure = error;
      throw error;
    });
    await bounded(startPromise, timeoutMs, startupTimeout);
    startupSucceeded = true;
    log.info('Copilot startup complete', { home, temporaryDirectory });
    return client;
  } catch (error) {
    if (error === startupTimeout) startupTimedOut = true;
    log.error('Copilot startup failed', {
      home, temporaryDirectory, error: error instanceof Error ? error.stack : String(error),
    });
    const cleanupErrors: unknown[] = [];
    try {
      if (client) cleanupErrors.push(...await client.stop());
      else {
        await retireResources();
        rmSync(temporaryDirectory, { recursive: true, force: true });
      }
    } catch (cleanupError) { cleanupErrors.push(cleanupError); }
    if (cleanupErrors.length) {
      log.error('Copilot startup cleanup failed', {
        temporaryDirectory, errors: cleanupErrors.map(error => error instanceof Error ? error.stack : String(error)),
      });
      throw new AggregateError([error, ...cleanupErrors], 'Local Copilot startup and cleanup failed', { cause: error });
    }
    throw error;
  }
}

/** Read the existing approved gh OAuth login; never copy its config or persist its token. */
export async function localGitHubToken(): Promise<string> {
  const env = { ...process.env };
  for (const key of ['GH_TOKEN', 'GITHUB_TOKEN', 'COPILOT_GITHUB_TOKEN', 'GH_ENTERPRISE_TOKEN', 'GITHUB_ENTERPRISE_TOKEN']) delete env[key];
  const { stdout } = await exec('gh', ['auth', 'token', '--hostname', 'github.com'], {
    env, windowsHide: true, timeout: 15_000,
  });
  const token = stdout.trim();
  if (!token || token.startsWith('ghp_') || token.startsWith('github_pat_')) {
    throw new Error('Local mode requires a GitHub CLI OAuth login with Copilot access; use gh auth login --web.');
  }

  return token;
}

/** Empty SDK clients can omit login metadata. Verify the exact supplied OAuth token, not another profile. */
export async function localCopilotIdentity(token: string): Promise<string> {
  const env: NodeJS.ProcessEnv = { ...process.env, GH_TOKEN: token };
  for (const key of ['GITHUB_TOKEN', 'COPILOT_GITHUB_TOKEN', 'GH_ENTERPRISE_TOKEN', 'GITHUB_ENTERPRISE_TOKEN']) delete env[key];
  const { stdout } = await exec('gh', ['api', '--hostname', 'github.com', 'user', '--jq', '.login'], {
    env, windowsHide: true, timeout: 15_000,
  });
  const login = stdout.trim();
  if (!login || !/^[a-zA-Z0-9_-]+$/.test(login)) throw new Error('GitHub OAuth identity metadata is unavailable');
  return login;
}
