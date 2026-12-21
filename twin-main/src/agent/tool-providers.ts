// Copyright (c) Microsoft Corporation.
// Licensed under the MIT License.

// Local tool providers.
//
// The owner can install extra in-process SDK tools by listing local ES modules
// in `<dataDir>/tool-providers.json`. Each module exports `provideTools(ctx)`;
// Twin calls it once per conversation worker and appends the returned tools
// after its built-in tools. Providers are owner-installed local code with the
// same trust as Twin itself. They are loaded once at startup, a failing
// provider is logged and skipped, and `TWIN_DISABLE_TOOL_PROVIDERS=1` turns the
// whole mechanism off.
//
// Handlers receive a third argument `{ turn }`: the trusted turn snapshotted
// when the SDK invoked the tool. Providers must authorize with that snapshot,
// not with ctx.getTurn(). Contract + trust model: docs/extension-api.md.
//
// Manifest:
//   { "version": 1,
//     "providers": [{ "id": "my-tools", "module": "C:\\abs\\path\\index.mjs",
//                     "enabled": true, "config": { ... } }] }

import { createHash, randomUUID } from 'node:crypto';
import { realpath as realpathCb } from 'node:fs';
import { readFile, stat } from 'node:fs/promises';
import { resolve } from 'node:path';
import { promisify } from 'node:util';
import { pathToFileURL } from 'node:url';
import { z } from 'zod';
import type { Tool, ToolInvocation } from '@microsoft/copilot-sdk';
import { getLogger, type Logger } from '../log.js';
import { ProviderDeliveryGrantSchema, type EnabledProviderDeliveryGrant,
  type ProviderDelivery, type ProviderDeliveryGrant } from './provider-delivery.js';
import { ProviderDeliveryError } from '../repo/provider-deliveries.js';
import { canonicalDeliveryJson } from './provider-delivery-content.js';

const log = getLogger('tool-providers');

export const TOOL_PROVIDERS_FILE = 'tool-providers.json';
export const TOOL_PROVIDERS_KILL_SWITCH = 'TWIN_DISABLE_TOOL_PROVIDERS';
/** A provider that has not returned its tools by then is skipped for that worker. */
const PROVIDE_TIMEOUT_MS = 10_000;

const ProviderEntrySchema = z.object({
  id: z.string().regex(/^[a-z][a-z0-9-]{1,31}$/, 'id must match /^[a-z][a-z0-9-]{1,31}$/'),
  module: z.string().min(1),
  enabled: z.boolean().default(true),
  config: z.unknown().optional(),
  delivery: ProviderDeliveryGrantSchema.optional(),
});

const ManifestSchema = z.object({
  version: z.literal(1),
  providers: z.array(ProviderEntrySchema),
});

/** What Twin knows about the turn currently being processed. */
export interface ToolProviderTurn {
  actorAadId?: string;
  actorName?: string;
  /** Provenance: 'teams', 'web-ui', 'schedule', 'twin-subagent', ... */
  source?: string;
  originEventId?: string;
  conversationId: string;
  /** Set when the turn came from another (verified) Twin bot. */
  botId?: string;
}

export type ToolProviderLog = Pick<Logger, 'debug' | 'info' | 'warn' | 'error'>;

export interface ToolProviderContext {
  conversationId: string;
  conversationKind: string;
  tenantId?: string;
  ownerAadId: string;
  botAppId?: string;
  providerId: string;
  providerConfig: unknown;
  /** Convenience lookup of the turn active right now (frozen), or undefined.
   *  Do NOT authorize with it inside a handler: after an await it can describe
   *  a later turn. Use the per-invocation `extras.turn` snapshot instead. */
  getTurn(): Readonly<ToolProviderTurn> | undefined;
  log: ToolProviderLog;
}

export type ProvideTools = (ctx: Readonly<ToolProviderContext>) => Tool<any>[] | Promise<Tool<any>[]>;

export interface LoadedToolProvider {
  id: string;
  module: string;
  sha256: string;
  config: unknown;
  delivery?: ProviderDeliveryGrant;
  provideTools: ProvideTools;
}

/** Shape returned by Twin's `currentActor()` for the dispatched turn. */
export interface ToolProviderActor {
  aadId?: string;
  botId?: string;
  name?: string;
  source?: string;
  turnId?: string;
}

export function toolProvidersManifestPath(dataDir: string): string {
  return resolve(dataDir, TOOL_PROVIDERS_FILE);
}

/** A provider module that has not finished importing by then is skipped. */
const IMPORT_TIMEOUT_MS = 10_000;

/**
 * True for a fully-qualified local path: `C:\...` / `C:/...` on Windows, `/...`
 * elsewhere. Rejects UNC and device paths (`\\server\share`, `\\?\`, `//host`),
 * root-relative (`\tools\x.mjs`) and drive-relative (`C:x.mjs`) forms.
 */
export function isFullyQualifiedLocalPath(p: string, platform: NodeJS.Platform = process.platform): boolean {
  if (/^[\\/]{2}/.test(p)) return false;
  if (platform === 'win32') return /^[A-Za-z]:[\\/]/.test(p);
  return p.startsWith('/');
}

export interface ToolProviderLoadDeps {
  /** Canonicalize a path (default: native realpath, resolving symlinks/junctions). */
  realpath?: (p: string) => Promise<string>;
  importModule?: (href: string) => Promise<unknown>;
  importTimeoutMs?: number;
  platform?: NodeJS.Platform;
}

const nativeRealpath = promisify(realpathCb.native);

function withDeadline<T>(value: T | Promise<T>, ms: number, what: string): Promise<T> {
  return new Promise<T>((resolvePromise, reject) => {
    // Deliberately referenced: a hung provider must not let the process (or a
    // test) exit before the deadline decides its fate.
    const timer = setTimeout(() => reject(new Error(`${what} timed out after ${ms} ms`)), ms);
    Promise.resolve(value).then(
      (v) => { clearTimeout(timer); resolvePromise(v); },
      (e) => { clearTimeout(timer); reject(e); },
    );
  });
}

async function loadOne(
  entry: { id: string; module: string; config?: unknown; delivery?: ProviderDeliveryGrant },
  deps: Required<ToolProviderLoadDeps>,
): Promise<LoadedToolProvider | undefined> {
  const fail = (reason: string, extra: Record<string, unknown> = {}) => {
    log.warn('toolProvider.skipped', { provider: entry.id, module: entry.module, reason, ...extra });
    return undefined;
  };
  if (!isFullyQualifiedLocalPath(entry.module, deps.platform)) {
    return fail('module must be a fully-qualified local path (no relative, root-relative, drive-relative or UNC paths)');
  }
  if (!/\.m?js$/i.test(entry.module)) return fail('module must be a .js or .mjs file');
  try {
    const resolved = await deps.realpath(entry.module);
    if (!isFullyQualifiedLocalPath(resolved, deps.platform)) {
      return fail('module resolves to a non-local path', { resolved });
    }
    const info = await stat(resolved);
    if (!info.isFile()) return fail('module is not a regular file', { resolved });
    const sha256 = createHash('sha256').update(await readFile(resolved)).digest('hex');
    const mod = await withDeadline(
      deps.importModule(pathToFileURL(resolved).href),
      deps.importTimeoutMs,
      'module import',
    ) as { provideTools?: unknown } | undefined;
    if (typeof mod?.provideTools !== 'function') return fail('module does not export provideTools(ctx)', { resolved });
    log.info('toolProvider.loaded', { provider: entry.id, module: entry.module, resolved, sha256 });
    return {
      id: entry.id,
      module: resolved,
      sha256,
      config: entry.config,
      ...(entry.delivery ? { delivery: entry.delivery } : {}),
      provideTools: mod.provideTools as ProvideTools,
    };
  } catch (err) {
    return fail('load failed', { err: (err as Error)?.message, stack: (err as Error)?.stack });
  }
}

/**
 * Read the manifest and import every enabled provider. Never throws: a missing
 * manifest yields no providers, an invalid manifest is warned about once, and a
 * provider that cannot be loaded (or takes longer than the import deadline) is
 * logged and skipped. Providers import in parallel, so one slow module costs at
 * most one deadline. Synchronous top-level blocking code cannot be preempted.
 */
export async function loadToolProviders(
  dataDir: string,
  env: NodeJS.ProcessEnv = process.env,
  deps: ToolProviderLoadDeps = {},
): Promise<LoadedToolProvider[]> {
  const manifestPath = toolProvidersManifestPath(dataDir);
  if (env[TOOL_PROVIDERS_KILL_SWITCH] === '1') {
    log.info('toolProvider.disabled', { reason: TOOL_PROVIDERS_KILL_SWITCH });
    return [];
  }
  let raw: string;
  try {
    raw = await readFile(manifestPath, 'utf8');
  } catch (err) {
    if ((err as NodeJS.ErrnoException).code === 'ENOENT') {
      log.debug('toolProvider.manifest absent', { path: manifestPath });
    } else {
      log.warn('toolProvider.manifest unreadable', { path: manifestPath, err: (err as Error).message });
    }
    return [];
  }
  let manifest: z.infer<typeof ManifestSchema>;
  try {
    const parsed = ManifestSchema.safeParse(JSON.parse(raw));
    if (!parsed.success) {
      log.warn('toolProvider.manifest invalid', { path: manifestPath, err: parsed.error.message });
      return [];
    }
    manifest = parsed.data;
  } catch (err) {
    log.warn('toolProvider.manifest invalid', { path: manifestPath, err: (err as Error).message });
    return [];
  }

  const full: Required<ToolProviderLoadDeps> = {
    realpath: deps.realpath ?? ((p) => nativeRealpath(p)),
    importModule: deps.importModule ?? ((href) => import(href)),
    importTimeoutMs: deps.importTimeoutMs ?? IMPORT_TIMEOUT_MS,
    platform: deps.platform ?? process.platform,
  };
  const seen = new Set<string>();
  const pending: Array<Promise<LoadedToolProvider | undefined>> = [];
  for (const entry of manifest.providers) {
    if (seen.has(entry.id)) {
      log.warn('toolProvider.skipped', { provider: entry.id, module: entry.module, reason: 'duplicate id' });
      continue;
    }
    seen.add(entry.id);
    if (!entry.enabled) { log.info('toolProvider.disabled', { provider: entry.id }); continue; }
    pending.push(loadOne(entry, full));
  }
  const loaded = (await Promise.all(pending)).filter((p): p is LoadedToolProvider => !!p);
  log.info('toolProvider.summary', {
    manifest: manifestPath,
    providers: loaded.map((p) => ({ id: p.id, module: p.module, sha256: p.sha256 })),
  });
  return loaded;
}

export function toolProviderPrefix(providerId: string): string {
  return `${providerId.replace(/-/g, '_')}_`;
}

export async function readProviderDeliveryGrant(
  dataDir: string, provider: LoadedToolProvider,
): Promise<EnabledProviderDeliveryGrant> {
  if (process.env[TOOL_PROVIDERS_KILL_SWITCH] === '1') throw new ProviderDeliveryError('DELIVERY_NOT_GRANTED');
  const manifest = ManifestSchema.parse(JSON.parse(await readFile(toolProvidersManifestPath(dataDir), 'utf8')));
  const entries = manifest.providers.filter(entry => entry.id === provider.id);
  const entry = entries.length === 1 ? entries[0] : undefined;
  if (!entry?.enabled || !entry.delivery?.enabled
    || canonicalDeliveryJson(entry.delivery) !== canonicalDeliveryJson(provider.delivery)
    || canonicalDeliveryJson({ config: entry.config }) !== canonicalDeliveryJson({ config: provider.config })
    || await nativeRealpath(entry.module) !== provider.module
    || entry.delivery.moduleSha256 !== provider.sha256
    || createHash('sha256').update(await readFile(provider.module)).digest('hex') !== provider.sha256) {
    throw new ProviderDeliveryError('DELIVERY_NOT_GRANTED');
  }
  return entry.delivery;
}

function freezeTurn(conversationId: string, actor: ToolProviderActor | undefined): Readonly<ToolProviderTurn> | undefined {
  if (!actor) return undefined;
  return Object.freeze({
    actorAadId: actor.aadId,
    actorName: actor.name,
    source: actor.source,
    originEventId: actor.turnId,
    conversationId,
    ...(actor.botId ? { botId: actor.botId } : {}),
  });
}

/**
 * Native Copilot CLI tool names a provider tool must never shadow. Taken from
 * the CLI's `tools.list` (1.0.97, win32) plus session-level tools it adds
 * outside that list. Not exhaustive across CLI versions: the worker also
 * retries session creation without provider tools if the runtime rejects one.
 */
export const RESERVED_NATIVE_TOOL_NAMES: ReadonlySet<string> = new Set([
  'bash', 'read_bash', 'write_bash', 'stop_bash', 'list_bash',
  'powershell', 'read_powershell', 'write_powershell', 'stop_powershell', 'list_powershell',
  'view', 'create', 'edit', 'str_replace_editor', 'apply_patch', 'glob', 'grep', 'rg',
  'web_fetch', 'web_search', 'skill', 'task', 'read_agent', 'list_agents', 'write_agent',
  'manage_schedule', 'report_intent', 'update_todo', 'store_memory', 'sql',
  'fetch_copilot_cli_documentation', 'tool_search_tool', 'ask_user', 'exit_plan_mode',
  'report_progress', 'think',
]);

/** Third argument Twin passes to every provider tool handler. */
export interface ToolProviderInvocationExtras {
  /** Trusted turn captured synchronously when the SDK invoked the tool.
   *  undefined (refuse privileged actions) when no turn was active, when the
   *  turn mixed messages from different actors/sources (steering), or when the
   *  call came from an SDK sub-agent (`invocation.agentId` set). */
  readonly turn: Readonly<ToolProviderTurn> | undefined;
  readonly delivery?: ProviderDelivery;
}

export type ProviderDeliveryFactory = (
  provider: LoadedToolProvider, turn: Readonly<ToolProviderTurn>, isOpen: () => boolean,
) => { api: ProviderDelivery; close(): void } | undefined;

/** Handler signature for provider tools. Twin calls it with a third argument;
 *  plain two-argument SDK handlers keep working unchanged. */
export type ToolProviderHandler<TArgs = unknown> = (
  args: TArgs,
  invocation: ToolInvocation,
  extras: ToolProviderInvocationExtras,
) => Promise<unknown> | unknown;

function wrapHandler(
  provider: LoadedToolProvider,
  conversationId: string,
  tool: Tool<any>,
  currentActor: () => ToolProviderActor | undefined,
  createDelivery?: ProviderDeliveryFactory,
): Tool<any> {
  const inner = tool.handler as unknown as ToolProviderHandler<any>;
  return {
    ...tool,
    handler: async (args: unknown, invocation: ToolInvocation) => {
      const started = Date.now();
      // Snapshot before any await: a later turn must not leak into this call.
      // SDK sub-agents can outlive the turn that started them, so their calls
      // get no turn at all.
      const providerId = provider.id;
      const subAgentId = invocation?.agentId;
      const turn = subAgentId ? undefined : freezeTurn(conversationId, currentActor());
      let open = true;
      let delivery: ReturnType<ProviderDeliveryFactory> = undefined;
      let extras: ToolProviderInvocationExtras = Object.freeze({ turn });
      try {
        if (turn && provider.delivery?.enabled) {
          delivery = createDelivery?.(provider, turn, () => open && !invocation?.signal?.aborted);
          if (delivery) extras = Object.freeze({ turn, delivery: delivery.api });
        }
        const result = await inner(args, invocation, extras);
        const ok = !(result && typeof result === 'object' && (result as { resultType?: unknown }).resultType === 'failure');
        log.info('toolProvider.call', { provider: providerId, tool: tool.name, conversationId, ok, ms: Date.now() - started, turn: !!extras.turn, ...(subAgentId ? { agentId: subAgentId } : {}) });
        return result;
      } catch (err) {
        // Exception text can carry paths or secrets: keep it in the local log,
        // give the model only a correlation id.
        const correlationId = randomUUID();
        log.warn('toolProvider.call', {
          provider: providerId, tool: tool.name, conversationId, ok: false, ms: Date.now() - started,
          turn: !!extras.turn, ...(subAgentId ? { agentId: subAgentId } : {}), correlationId, err: (err as Error)?.message ?? String(err), stack: (err as Error)?.stack,
        });
        return {
          resultType: 'failure' as const,
          textResultForLlm: JSON.stringify({ error: 'TOOL_PROVIDER_ERROR', correlationId }),
        };
      } finally {
        open = false;
        delivery?.close();
      }
    },
  };
}

/**
 * Ask each provider for its tools for one conversation worker. Tools whose
 * name lacks the provider prefix or collides with an existing tool are
 * dropped with a warning. Never throws.
 */
export async function buildProviderTools(input: {
  providers: readonly LoadedToolProvider[];
  conversationId: string;
  conversationKind: string;
  tenantId?: string;
  ownerAadId: string;
  botAppId?: string;
  existingToolNames: Iterable<string>;
  currentActor: () => ToolProviderActor | undefined;
  timeoutMs?: number;
  createDelivery?: ProviderDeliveryFactory;
}): Promise<Tool<any>[]> {
  const taken = new Set(input.existingToolNames);
  const out: Tool<any>[] = [];
  for (const provider of input.providers) {
    const plog = getLogger('tool-provider', { provider: provider.id, conversationId: input.conversationId });
    const ctx: ToolProviderContext = Object.freeze({
      conversationId: input.conversationId,
      conversationKind: input.conversationKind,
      tenantId: input.tenantId,
      ownerAadId: input.ownerAadId,
      botAppId: input.botAppId,
      providerId: provider.id,
      providerConfig: provider.config,
      getTurn: () => freezeTurn(input.conversationId, input.currentActor()),
      log: Object.freeze({ debug: plog.debug, info: plog.info, warn: plog.warn, error: plog.error }),
    });
    let returned: unknown;
    try {
      returned = await withDeadline(provider.provideTools(ctx), input.timeoutMs ?? PROVIDE_TIMEOUT_MS, 'provideTools');
    } catch (err) {
      log.warn('toolProvider.provide failed', {
        provider: provider.id, conversationId: input.conversationId,
        err: (err as Error)?.message, stack: (err as Error)?.stack,
      });
      continue;
    }
    if (!Array.isArray(returned)) {
      log.warn('toolProvider.provide failed', {
        provider: provider.id, conversationId: input.conversationId, err: 'provideTools must return an array of tools',
      });
      continue;
    }
    const prefix = toolProviderPrefix(provider.id);
    const accepted: string[] = [];
    for (const tool of returned as Tool<any>[]) {
      const name = (tool as { name?: unknown } | null)?.name;
      const drop = (reason: string) => log.warn('toolProvider.tool dropped', {
        provider: provider.id, conversationId: input.conversationId, tool: typeof name === 'string' ? name : null, reason,
      });
      if (!tool || typeof name !== 'string' || typeof tool.handler !== 'function') { drop('not a tool (needs name + handler)'); continue; }
      if (!name.startsWith(prefix) || name.length === prefix.length) { drop(`name must start with ${prefix}`); continue; }
      if (taken.has(name) || RESERVED_NATIVE_TOOL_NAMES.has(name)) { drop('name collides with an existing tool'); continue; }
      if ((tool as { overridesBuiltInTool?: unknown }).overridesBuiltInTool) { drop('overridesBuiltInTool is not allowed'); continue; }
      taken.add(name);
      out.push(wrapHandler(provider, input.conversationId, tool, input.currentActor, input.createDelivery));
      accepted.push(name);
    }
    log.info('toolProvider.tools', { provider: provider.id, conversationId: input.conversationId, tools: accepted });
  }
  return out;
}
