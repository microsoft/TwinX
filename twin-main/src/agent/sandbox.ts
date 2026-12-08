// Copilot SDK native OS-level command & MCP sandbox configuration (MXC / Seatbelt / bwrap).
//
// Twin does NOT implement a custom OS sandbox; it validates and passes through
// `@microsoft/copilot-sdk`'s native `SandboxConfig` on session create/resume and
// surfaces host-capability diagnostics from `client.rpc.sandbox.getHostSupport()`.

import type { CopilotClient, SandboxConfig } from '@microsoft/copilot-sdk';
import { z } from 'zod';
import { getLogger, type Logger } from '../log.js';

export type SandboxHostSupport = Awaited<ReturnType<CopilotClient['rpc']['sandbox']['getHostSupport']>>;

const slog = getLogger('sandbox');

const SandboxNetworkProxySchema = z.object({
  url: z.string().trim().min(1),
  username: z.string().optional(),
  password: z.string().optional(),
}).strict();

const SandboxFilesystemSchema = z.object({
  readwritePaths: z.array(z.string().min(1)).optional(),
  readonlyPaths: z.array(z.string().min(1)).optional(),
  deniedPaths: z.array(z.string().min(1)).optional(),
  enumeratePaths: z.array(z.string().min(1)).optional(),
}).strict();

const SandboxNetworkSchema = z.object({
  allowedHosts: z.array(z.string().min(1)).optional(),
  blockedHosts: z.array(z.string().min(1)).optional(),
  allowOutbound: z.boolean().optional(),
  allowLocalNetwork: z.boolean().optional(),
  proxy: SandboxNetworkProxySchema.optional(),
}).strict();

const SandboxSeatbeltSchema = z.object({
  keychainAccess: z.boolean().optional(),
  extraMachLookups: z.array(z.string().min(1)).optional(),
}).strict();

const SandboxUserPolicySchema = z.object({
  filesystem: SandboxFilesystemSchema.optional(),
  network: SandboxNetworkSchema.optional(),
  seatbelt: SandboxSeatbeltSchema.optional(),
  capabilities: z.array(z.string().min(1)).optional(),
}).strict();

const SandboxAuthSchema = z.object({
  git: z.boolean().optional(),
  gh: z.boolean().optional(),
}).strict();

const SandboxCredentialsSchema = z.object({
  envVars: z.record(
    z.string().min(1),
    z.object({ injectHosts: z.array(z.string().min(1)).min(1) }).strict(),
  ),
}).strict();

const SandboxFieldsSchema = z.object({
  enabled: z.boolean().optional(),
  userPolicy: SandboxUserPolicySchema.optional(),
  addCurrentWorkingDirectory: z.boolean().optional(),
  sandboxMcpServers: z.boolean().optional(),
  sandboxLspServers: z.boolean().optional(),
  sandboxExtensions: z.boolean().optional(),
  allowBypass: z.boolean().optional(),
  auth: SandboxAuthSchema.optional(),
  credentials: SandboxCredentialsSchema.optional(),
  allowDevToolAccess: z.boolean().optional(),
  allowTempStorage: z.boolean().optional(),
  /** When true, fail closed instead of falling back if the host cannot enforce the sandbox. */
  failIfUnavailable: z.boolean().optional(),
}).strict();

export const SandboxConversationOverrideSchema = SandboxFieldsSchema;
export type SandboxConversationOverride = z.infer<typeof SandboxConversationOverrideSchema>;

export const SandboxOverrideSchema = SandboxFieldsSchema.extend({
  /** Optional per-conversation or per-channel-scope sandbox overrides. */
  conversations: z.record(z.string().min(1), SandboxConversationOverrideSchema).optional(),
}).strict();
export type SandboxOverride = z.infer<typeof SandboxOverrideSchema>;

export interface ResolvedSandboxPolicy {
  config: SandboxConfig;
  failIfUnavailable: boolean;
}

export class SandboxUnavailableError extends Error {
  readonly code = 'SANDBOX_UNAVAILABLE';
  constructor(message: string) {
    super(message);
    this.name = 'SandboxUnavailableError';
  }
}

export function validateSandboxOverride(raw: unknown): SandboxOverride | undefined {
  if (raw === undefined || raw === null) return undefined;
  return SandboxOverrideSchema.parse(raw);
}

function mergeUserPolicy(
  base?: SandboxConfig['userPolicy'],
  extra?: SandboxConfig['userPolicy'],
): SandboxConfig['userPolicy'] | undefined {
  if (!base && !extra) return undefined;
  const filesystem = base?.filesystem || extra?.filesystem
    ? { ...base?.filesystem, ...extra?.filesystem }
    : undefined;
  const network = base?.network || extra?.network
    ? { ...base?.network, ...extra?.network }
    : undefined;
  const seatbelt = base?.seatbelt || extra?.seatbelt
    ? { ...base?.seatbelt, ...extra?.seatbelt }
    : undefined;
  const capabilities = extra?.capabilities ?? base?.capabilities;
  return {
    ...(filesystem ? { filesystem } : {}),
    ...(network ? { network } : {}),
    ...(seatbelt ? { seatbelt } : {}),
    ...(capabilities ? { capabilities } : {}),
  };
}

function mergeSandboxFields(
  base?: SandboxConversationOverride,
  extra?: SandboxConversationOverride,
): SandboxConversationOverride {
  if (!base) return extra ? { ...extra } : {};
  if (!extra) return { ...base };
  const userPolicy = mergeUserPolicy(base.userPolicy, extra.userPolicy);
  const auth = base.auth || extra.auth ? { ...base.auth, ...extra.auth } : undefined;
  const credentials = base.credentials || extra.credentials
    ? { envVars: { ...base.credentials?.envVars, ...extra.credentials?.envVars } }
    : undefined;
  return {
    ...base,
    ...extra,
    ...(userPolicy ? { userPolicy } : {}),
    ...(auth ? { auth } : {}),
    ...(credentials ? { credentials } : {}),
  };
}

/**
 * Resolve the effective SDK `SandboxConfig` for a session.
 *
 * Returns `undefined` when no sandbox override applies, preserving default
 * unsandboxed sessions without passing `sandbox` to the Copilot SDK or making
 * host-support RPC calls.
 */
export function resolveSandboxPolicy(
  override: SandboxOverride | undefined,
  options?: {
    conversationId?: string;
    scopeId?: string;
  },
): ResolvedSandboxPolicy | undefined {
  const { conversations, ...globalFields } = override ?? {};
  const scopeOverride = options?.scopeId && options.scopeId !== options.conversationId
    ? conversations?.[options.scopeId]
    : undefined;
  const convOverride = options?.conversationId ? conversations?.[options.conversationId] : undefined;

  const merged = mergeSandboxFields(mergeSandboxFields(globalFields, scopeOverride), convOverride);
  // TwinX defaults to Copilot command & MCP sandboxing ON on supported hosts;
  // callers can explicitly opt out with `{ enabled: false }`.
  const enabled = merged.enabled ?? true;

  if (!enabled) {
    return {
      config: { enabled: false },
      failIfUnavailable: false,
    };
  }

  const config: SandboxConfig = {
    enabled: true,
    sandboxMcpServers: merged.sandboxMcpServers ?? true,
    addCurrentWorkingDirectory: merged.addCurrentWorkingDirectory ?? true,
    allowTempStorage: merged.allowTempStorage ?? true,
    allowBypass: merged.allowBypass ?? false,
    ...(merged.sandboxLspServers !== undefined ? { sandboxLspServers: merged.sandboxLspServers } : {}),
    ...(merged.sandboxExtensions !== undefined ? { sandboxExtensions: merged.sandboxExtensions } : {}),
    ...(merged.allowDevToolAccess !== undefined ? { allowDevToolAccess: merged.allowDevToolAccess } : {}),
    ...(merged.userPolicy ? { userPolicy: merged.userPolicy } : {}),
    ...(merged.auth ? { auth: merged.auth } : {}),
    ...(merged.credentials ? { credentials: merged.credentials } : {}),
  };

  return {
    config,
    failIfUnavailable: merged.failIfUnavailable === true,
  };
}

export interface SandboxHostProbeClient {
  rpc?: {
    sandbox?: {
      getHostSupport?: () => Promise<SandboxHostSupport>;
    };
  };
}

function collectMissingCapabilities(
  config: SandboxConfig,
  support: SandboxHostSupport,
): Array<{ name: string; reason?: string }> {
  const caps = new Map(support.capabilities.map(cap => [cap.name, cap]));
  const missing: Array<{ name: string; reason?: string }> = [];
  const check = (name: string, needed: boolean) => {
    if (!needed) return;
    const cap = caps.get(name);
    if (cap && !cap.supported) missing.push({ name, reason: cap.reason });
  };
  const net = config.userPolicy?.network;
  const fs = config.userPolicy?.filesystem;
  check('shell', true);
  check('network', net?.allowOutbound !== false);
  check('network_filtering', Boolean(net?.allowedHosts?.length || net?.blockedHosts?.length || net?.proxy));
  check('denied_paths', Boolean(fs?.deniedPaths?.length));
  check('filesystem_enumeration', true);
  return missing;
}

/**
 * Check Copilot host sandbox support before session create/resume.
 *
 * - No policy -> returns `undefined` (zero overhead on internal deployments).
 * - Policy disabled (`enabled: false`) -> passes `{ enabled: false }` directly
 *   (enterprise managed policy floors in Copilot CLI still apply).
 * - Policy enabled on unsupported host:
 *   - `failIfUnavailable: true` -> throws `SandboxUnavailableError` (fail-closed).
 *   - `failIfUnavailable: false` -> logs warning with prerequisites and falls back
 *     to `{ enabled: false }`.
 */
export async function resolveSessionSandbox(
  client: SandboxHostProbeClient,
  policy: ResolvedSandboxPolicy | undefined,
  logger: Logger = slog,
): Promise<SandboxConfig | undefined> {
  if (!policy) return undefined;
  if (!policy.config.enabled) return policy.config;

  const getHostSupport = client.rpc?.sandbox?.getHostSupport;
  if (typeof getHostSupport !== 'function') {
    if (policy.failIfUnavailable) {
      throw new SandboxUnavailableError(
        'SANDBOX_UNAVAILABLE: Copilot runtime does not expose sandbox host support checks (failIfUnavailable=true).',
      );
    }
    logger.warn('sandbox host support RPC unavailable; delegating enforcement to Copilot runtime');
    return policy.config;
  }

  let support: SandboxHostSupport;
  try {
    support = await getHostSupport();
  } catch (err) {
    const reason = err instanceof Error ? err.message : String(err);
    if (policy.failIfUnavailable) {
      throw new SandboxUnavailableError(
        `SANDBOX_UNAVAILABLE: Could not verify Copilot command sandbox support on this host (failIfUnavailable=true): ${reason}`,
      );
    }
    logger.warn('sandbox host support probe failed; delegating enforcement to Copilot runtime', {
      err: reason,
    });
    return policy.config;
  }

  if (!support.supported) {
    const reason = support.reason?.trim() || 'OS command sandbox backend is not available on this host.';
    if (policy.failIfUnavailable) {
      throw new SandboxUnavailableError(
        `SANDBOX_UNAVAILABLE: Copilot command sandbox is required (failIfUnavailable=true) but unsupported on this host: ${reason}`,
      );
    }
    logger.warn('sandbox unsupported on this host; falling back to unsandboxed session (set sandbox.failIfUnavailable=true to fail closed)', {
      reason,
      capabilities: support.capabilities,
    });
    return { enabled: false };
  }

  const missing = collectMissingCapabilities(policy.config, support);
  if (missing.length > 0) {
    logger.warn('sandbox enabled with partial host capability support', {
      missingCapabilities: missing,
    });
  }
  return policy.config;
}
