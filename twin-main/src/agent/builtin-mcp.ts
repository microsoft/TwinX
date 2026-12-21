// Copyright (c) Microsoft Corporation.
// Licensed under the MIT License.

// Built-in MCP server registry (issue #43).
//
// Twin ships a curated set of MCP servers in `config/builtin-mcp-servers.json`
// (staged into the bundle next to `agents/`). Each chat can toggle any of them
// on/off (per-chat `enabled_builtin_mcp_json` column). At worker spawn the
// enabled built-ins are merged with the user's GLOBAL MCP config and passed to
// the Copilot CLI as explicit `CreateSessionOptions.mcpServers`.
//
// The CLI normally discovers user-global MCP configuration. Peer profiles
// isolate config/state, so their orchestrator explicitly inherits the source
// profile's MCP definitions and disables through loadGlobalMcpConfig.
//
// No secrets are ever baked into the shipped JSON (AGENTS.md identity rule):
// servers that need a token must obtain it from the environment / a token
// broker at runtime, never from this file.

import { readFileSync } from 'node:fs';
import { homedir } from 'node:os';
import { dirname, join, resolve } from 'node:path';
import { fileURLToPath } from 'node:url';
import { z } from 'zod';
import type { MCPServerConfig } from '@microsoft/copilot-sdk';
import { getLogger } from '../log.js';
import { REPO_DATA_DIR } from '../config.js';
import { ensureWorkiq, workiqEntry } from './workiq-install.js';

const log = getLogger('builtin-mcp');

const here = dirname(fileURLToPath(import.meta.url));
// Compiled location is dist/agent/builtin-mcp.js → pkgRoot is two levels up,
// matching how AGENTS_DIR resolves agents/ in agent-files/index.ts.
export const BUILTIN_MCP_CONFIG_PATH = resolve(here, '..', '..', 'config', 'builtin-mcp-servers.json');

// MCP server config shapes, mirroring the SDK's MCPServerConfig union
// (MCPStdioServerConfig | MCPHTTPServerConfig). Kept permissive (passthrough)
// so a future SDK field doesn't reject an otherwise-valid entry.
const McpStdioSchema = z
  .object({
    type: z.enum(['local', 'stdio']).optional(),
    command: z.string().min(1),
    args: z.array(z.string()).optional(),
    env: z.record(z.string(), z.string()).optional(),
    tools: z.array(z.string()).optional(),
  })
  .loose();

const McpHttpSchema = z
  .object({
    type: z.enum(['http', 'sse']),
    url: z.string().min(1),
    headers: z.record(z.string(), z.string()).optional(),
    tools: z.array(z.string()).optional(),
  })
  .loose();

const McpServerSchema = z.union([McpHttpSchema, McpStdioSchema]);

function readInheritedMcpFile<T>(path: string, schema: z.ZodType<T>): T {
  let raw: unknown;
  try {
    raw = JSON.parse(readFileSync(path, 'utf8'));
  } catch (error) {
    if ((error as NodeJS.ErrnoException).code === 'ENOENT') return schema.parse({});
    log.error('inherited MCP file read failed', { path });
    throw new Error(`Cannot read inherited MCP configuration: ${path}`);
  }
  const parsed = schema.safeParse(raw);
  if (!parsed.success) {
    log.error('inherited MCP file invalid', { path });
    throw new Error(`Invalid inherited MCP configuration: ${path}`);
  }
  return parsed.data;
}

/** Inherit only MCP configuration, never the source profile's session state. */
export function loadGlobalMcpConfig(
  configDir = process.env.COPILOT_HOME || join(homedir(), '.copilot'),
): { servers: Record<string, MCPServerConfig>; disabledServers: string[] } {
  const config = readInheritedMcpFile(join(configDir, 'mcp-config.json'), z.object({
    mcpServers: z.record(z.string(), z.union([
      McpHttpSchema.extend({ type: z.enum(['http', 'sse']).default('http') }),
      McpStdioSchema,
    ])).default({}),
  }));
  const settings = readInheritedMcpFile(join(configDir, 'settings.json'), z.object({
    disabledMcpServers: z.array(z.string()).default([]),
  }));
  return {
    servers: Object.fromEntries(Object.entries(config.mcpServers)
      .map(([name, server]) => [name, { ...server, tools: server.tools ?? ['*'] }])),
    disabledServers: settings.disabledMcpServers,
  };
}

/** Read-only count of enabled local/stdio MCP servers configured in global
 *  `mcp-config.json` (excluding `disabledMcpServers`). Returns `null` if the
 *  config cannot be read or parsed so observability never fails callers. */
export function countConfiguredGlobalStdioMcpServers(
  configDir = process.env.COPILOT_HOME || join(homedir(), '.copilot'),
): number | null {
  try {
    const { servers, disabledServers } = loadGlobalMcpConfig(configDir);
    const disabled = new Set(disabledServers);
    let count = 0;
    for (const [name, server] of Object.entries(servers)) {
      if (disabled.has(name)) continue;
      if (server.type !== 'http' && server.type !== 'sse') count += 1;
    }
    return count;
  } catch {
    return null;
  }
}

const toolName = z.string().regex(/^[a-zA-Z0-9_-]+$/);
const BuiltinServerSchema = z.object({
  id: z
    .string()
    .min(1)
    .regex(/^[a-z0-9][a-z0-9_-]*$/, 'id must be a lowercase slug (a-z, 0-9, _, -)'),
  displayName: z.string().min(1),
  description: z.string().default(''),
  optInTools: z.array(toolName).default([]),
  mcp: McpServerSchema.and(z.object({ tools: z.array(toolName).nonempty() })),
}).refine(({ mcp, optInTools }) => {
  const tools = [...mcp.tools, ...optInTools];
  return new Set(tools).size === tools.length;
}, 'duplicate built-in tool');

const RegistrySchema = z.object({
  version: z.literal(1),
  servers: z.array(BuiltinServerSchema),
});

export type BuiltinMcpServer = z.infer<typeof BuiltinServerSchema>;
export interface BuiltinMcpRegistry {
  version: 1;
  servers: BuiltinMcpServer[];
}

/** Lightweight metadata for the per-chat toggle UI (no `mcp` block). */
export interface BuiltinMcpServerMeta {
  id: string;
  displayName: string;
  description: string;
  defaultTools: string[];
  optInTools: string[];
}

let cached: BuiltinMcpRegistry | null = null;
let cacheLoaded = false;

/**
 * Load + validate the shipped registry. Cached after first read. Missing /
 * malformed file is non-fatal: logs a warning and returns an empty registry
 * (the feature just shows no built-in servers).
 */
export function loadBuiltinMcpRegistry(opts: { force?: boolean } = {}): BuiltinMcpRegistry {
  if (cacheLoaded && !opts.force && cached) return cached;
  cacheLoaded = true;
  try {
    const raw = readFileSync(BUILTIN_MCP_CONFIG_PATH, 'utf8');
    const parsed = RegistrySchema.parse(JSON.parse(raw));
    // Reject duplicate ids — they'd make getBuiltinMcpServer ambiguous.
    const seen = new Set<string>();
    for (const s of parsed.servers) {
      if (seen.has(s.id)) throw new Error(`duplicate built-in MCP id '${s.id}'`);
      seen.add(s.id);
    }
    cached = parsed;
    log.info('registry loaded', {
      path: BUILTIN_MCP_CONFIG_PATH,
      count: parsed.servers.length,
      ids: parsed.servers.map((s) => s.id),
    });
    return cached;
  } catch (err) {
    const e = err as NodeJS.ErrnoException;
    if (e.code === 'ENOENT') {
      log.info('registry file absent — no built-in MCP servers', { path: BUILTIN_MCP_CONFIG_PATH });
    } else {
      log.error('registry load failed — treating as empty', {
        path: BUILTIN_MCP_CONFIG_PATH,
        err: (err as Error).message,
      });
    }
    cached = { version: 1, servers: [] };
    return cached;
  }
}

export function listBuiltinMcpServers(): BuiltinMcpServerMeta[] {
  return loadBuiltinMcpRegistry().servers.map((s) => ({
    id: s.id,
    displayName: s.displayName,
    description: s.description,
    defaultTools: s.mcp.tools,
    optInTools: s.optInTools,
  }));
}

export function getBuiltinMcpServer(id: string): BuiltinMcpServer | undefined {
  return loadBuiltinMcpRegistry().servers.find((s) => s.id === id);
}

/** Set of valid built-in ids — used to prune stale toggles. */
export function builtinMcpIds(): Set<string> {
  return new Set(loadBuiltinMcpRegistry().servers.map((s) => s.id));
}

export const WORKIQ_MCP_ID = 'workiq';

export const builtinMcpToolsSchema = z.custom<Record<string, string[]>>(selections =>
  selections !== null && typeof selections === 'object' && !Array.isArray(selections)
  && Object.entries(selections).every(([id, names]) => {
    const server = getBuiltinMcpServer(id);
    return server && Array.isArray(names) && names.length > 0 && new Set(names).size === names.length
      && names.every(name => server.mcp.tools.includes(name) || server.optInTools.includes(name));
  }));

/**
 * Enforce per-conversation WorkIQ enablement at the MCP server/disable layer.
 * - When WorkIQ is enabled for the conversation: leave servers and disabledServers
 *   intact so the explicit, tool-restricted built-in takes precedence.
 * - When WorkIQ is disabled for the conversation: strip any `workiq` server from
 *   injected configs and add `'workiq'` to `disabledMcpServers` so Copilot CLI
 *   config discovery does not mount WorkIQ behind the user's back.
 */
export function applyWorkiqMcpPolicy(input: {
  workiqEnabled: boolean;
  mcpServers: Record<string, MCPServerConfig>;
  disabledMcpServers?: string[];
}): {
  mcpServers: Record<string, MCPServerConfig>;
  disabledMcpServers?: string[];
} {
  if (input.workiqEnabled) {
    return {
      mcpServers: input.mcpServers,
      disabledMcpServers: input.disabledMcpServers,
    };
  }
  const mcpServers = { ...input.mcpServers };
  delete mcpServers[WORKIQ_MCP_ID];
  const disabledMcpServers = [...new Set([...(input.disabledMcpServers ?? []), WORKIQ_MCP_ID])];
  return { mcpServers, disabledMcpServers };
}

export interface ResolvedMcpServers {
  /** Explicit `mcpServers` to set on the SDK CreateSessionOptions. */
  servers: Record<string, MCPServerConfig>;
  /** The built-in ids actually injected (after pruning stale toggles). */
  ids: string[];
  /** Toggled ids that no longer resolve to a shipped built-in (skipped). */
  unknownIds: string[];
  prepareWorkiq?: () => Promise<void>;
}

/**
 * Explicit servers override same-name CLI discoveries. Never hand an empty
 * allowlist to the CLI or let a discovered server widen a selection.
 */
export function resolveMcpServers(
  enabledBuiltinIds: string[],
  selections: Record<string, string[]> | null = null,
  dataDir = REPO_DATA_DIR,
): ResolvedMcpServers {
  const servers: Record<string, MCPServerConfig> = {};
  const ids: string[] = [];
  const unknownIds: string[] = [];
  let prepareWorkiq: ResolvedMcpServers['prepareWorkiq'];

  for (const id of enabledBuiltinIds) {
    const def = getBuiltinMcpServer(id);
    if (!def) {
      unknownIds.push(id); // stale toggle — built-in no longer exists
      continue;
    }
    const tools = selections && Object.hasOwn(selections, id) ? selections[id] : def.mcp.tools;
    if (!builtinMcpToolsSchema.safeParse({ [id]: tools }).success) {
      log.error('invalid saved tool selection; disabling server', { id });
      continue;
    }
    if (id === WORKIQ_MCP_ID) {
      if (def.mcp.type !== 'stdio') throw new Error('Built-in WorkIQ requires stdio.');
      const dir = join(dataDir, 'mcp-workiq');
      prepareWorkiq = () => ensureWorkiq(dir);
      servers[id] = { ...def.mcp, command: process.execPath, args: [workiqEntry(dir), ...def.mcp.args ?? []], tools };
    } else {
      servers[id] = { ...def.mcp, tools };
    }
    ids.push(id);
  }

  return { servers, ids, unknownIds, prepareWorkiq };
}
