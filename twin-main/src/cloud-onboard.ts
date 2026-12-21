// Copyright (c) Microsoft Corporation.
// Licensed under the MIT License.

// Cloud onboarding: pick a bot from the relay instead of hand-uploading a zip.
//
// The zip flow still works and is untouched. This module adds the alternative:
//
//   1. Resolve a relay base URL from the public short link (or an override).
//   2. Mint an AAD token from the user's existing `az login` session — the same
//      session the rest of the agent already depends on. There is no separate
//      sign-in.
//   3. Ask that relay which relay instances exist, then query every one of them
//      for bots owned by the signed-in user and merge the results locally.
//   4. Download the chosen bot's bundle — byte-for-byte the same zip the portal
//      hands out — and feed it to the existing onboarding path.
//
// A relay that is slow or broken contributes an error row, never a failure of
// the whole listing.

import { createAzureCliCredential, getAzureCliToken, invalidateAzureCliToken } from './auth/azure-cli-path.js';
import { getLogger } from './log.js';

const log = getLogger('cloud-onboard');

/** Point the client at your self-hosted relay base URL. */
export const BOOTSTRAP_ENV = 'TWIN_RELAY_BOOTSTRAP_URL';

/** Portal AAD scope for your self-hosted relay's Entra app registration. */
export const PORTAL_SCOPE_ENV = 'TWIN_PORTAL_SCOPE';

const REQUEST_TIMEOUT_MS = 15_000;

export interface CloudBot {
  botAppId: string;
  displayName: string;
  /** True when some machine currently holds this bot's relay connection. */
  online: boolean;
  createdAt: number | null;
  /** Origin of the relay that owns this bot — needed to download its bundle. */
  relayBaseUrl: string;
  instanceId: string;
}

export interface RelayError {
  baseUrl: string;
  instanceId: string;
  error: string;
}

export interface CloudBotsResult {
  bootstrapBase: string;
  bots: CloudBot[];
  relayErrors: RelayError[];
}

function trimSlash(u: string): string {
  return u.replace(/\/+$/, '');
}

/** Resolve the relay to bootstrap from via `TWIN_RELAY_BOOTSTRAP_URL`. */
export async function resolveBootstrapBase(env: NodeJS.ProcessEnv = process.env): Promise<string> {
  const override = env[BOOTSTRAP_ENV]?.trim();
  if (override) {
    const base = trimSlash(new URL(override).origin);
    log.info('bootstrap base from override', { env: BOOTSTRAP_ENV, base });
    return base;
  }
  throw new Error(
    `Cloud onboarding requires ${BOOTSTRAP_ENV}. ` +
    `Set ${BOOTSTRAP_ENV} to your relay base URL (e.g. https://my-twin-relay.azurewebsites.net) or import a bot .zip bundle instead.`,
  );
}

/** Resolve the AAD scope used for portal API calls via `TWIN_PORTAL_SCOPE`. */
export function resolvePortalScope(env: NodeJS.ProcessEnv = process.env): string {
  const override = env[PORTAL_SCOPE_ENV]?.trim();
  if (override) return override;
  throw new Error(
    `Cloud onboarding requires ${PORTAL_SCOPE_ENV}. ` +
    `Set ${PORTAL_SCOPE_ENV} to your portal AAD scope (e.g. api://<portal-app-id>/.default) or import a bot .zip bundle instead.`,
  );
}

/** Mint a portal token from the user's `az login` session.
 *
 *  Every relay shares this audience, so one token covers the whole fan-out.
 */
export async function getPortalToken(): Promise<string> {
  const credential = createAzureCliCredential();
  const token = await getAzureCliToken(credential, resolvePortalScope());
  if (!token?.token) throw new Error('az login did not return a token — run `az login` and retry');
  return token.token;
}

async function portalJson<T>(baseUrl: string, path: string, token: string): Promise<T> {
  const res = await fetch(`${trimSlash(baseUrl)}${path}`, {
    headers: { authorization: `Bearer ${token}`, accept: 'application/json' },
    signal: AbortSignal.timeout(REQUEST_TIMEOUT_MS),
  });
  if (!res.ok) {
    if (res.status === 401) {
      try { invalidateAzureCliToken(resolvePortalScope()); } catch { /* scope unavailable */ }
    }
    const body = await res.text().catch(() => '');
    throw new Error(`HTTP ${res.status} ${path}${body ? ` — ${body.slice(0, 200)}` : ''}`);
  }
  return (await res.json()) as T;
}

/** The relay catalog. Falls back to the bootstrap relay alone when the
 *  endpoint is missing (an older relay that hasn't been updated yet). */
export async function listInstances(
  bootstrapBase: string,
  token: string,
): Promise<Array<{ instanceId: string; baseUrl: string }>> {
  try {
    const body = await portalJson<{ instances?: Array<{ instanceId: string; baseUrl: string }> }>(
      bootstrapBase,
      '/portal/api/instances',
      token,
    );
    const instances = (body.instances ?? []).filter((i) => i?.baseUrl);
    if (instances.length) return instances;
  } catch (err) {
    log.warn('instance catalog unavailable — using the bootstrap relay only', {
      bootstrapBase,
      err: (err as Error).message,
    });
  }
  return [{ instanceId: 'self', baseUrl: trimSlash(bootstrapBase) }];
}

interface PortalBotRow {
  botAppId: string;
  displayName: string;
  online?: boolean;
  createdAt?: number;
}

async function listBotsOn(
  instance: { instanceId: string; baseUrl: string },
  token: string,
): Promise<CloudBot[]> {
  const out: CloudBot[] = [];
  let offset: number | null = 0;
  // The listing is paginated; walk it so a user with many bots sees all of them.
  while (offset !== null) {
    const body: { bots?: PortalBotRow[]; nextOffset?: number | null } = await portalJson(
      instance.baseUrl,
      `/portal/api/bots?offset=${offset}`,
      token,
    );
    for (const b of body.bots ?? []) {
      if (!b?.botAppId) continue;
      out.push({
        botAppId: b.botAppId,
        displayName: b.displayName ?? b.botAppId,
        online: b.online === true,
        createdAt: typeof b.createdAt === 'number' ? b.createdAt : null,
        relayBaseUrl: trimSlash(instance.baseUrl),
        instanceId: instance.instanceId,
      });
    }
    offset = typeof body.nextOffset === 'number' ? body.nextOffset : null;
  }
  return out;
}

/** Query every relay instance for the signed-in user's bots.
 *
 *  Newest first, so the bot the user most likely wants is at the top. A relay
 *  that fails is reported alongside the bots that did load — partial results
 *  beat an error page.
 */
export async function discoverBots(): Promise<CloudBotsResult> {
  const bootstrapBase = await resolveBootstrapBase();
  const token = await getPortalToken();
  const instances = await listInstances(bootstrapBase, token);

  const settled = await Promise.allSettled(instances.map((i) => listBotsOn(i, token)));
  const bots: CloudBot[] = [];
  const relayErrors: RelayError[] = [];
  settled.forEach((result, idx) => {
    const instance = instances[idx];
    if (result.status === 'fulfilled') bots.push(...result.value);
    else {
      relayErrors.push({
        baseUrl: instance.baseUrl,
        instanceId: instance.instanceId,
        error: (result.reason as Error)?.message ?? String(result.reason),
      });
    }
  });

  // Same bot visible from two instances: keep the first occurrence.
  const seen = new Set<string>();
  const unique = bots.filter((b) => (seen.has(b.botAppId) ? false : (seen.add(b.botAppId), true)));
  unique.sort((a, b) => (b.createdAt ?? 0) - (a.createdAt ?? 0));

  log.info('discovered bots', {
    bootstrapBase,
    instances: instances.length,
    bots: unique.length,
    failedRelays: relayErrors.length,
  });
  return { bootstrapBase, bots: unique, relayErrors };
}

const UUID_RE = /^[0-9a-f]{8}-[0-9a-f]{4}-[0-9a-f]{4}-[0-9a-f]{4}-[0-9a-f]{12}$/i;

/** Validate that a caller-supplied relay URL matches a trusted discovered origin
 *  so we never send the user's Portal bearer token to an arbitrary host. */
export async function resolveTrustedRelayBase(
  relayBaseUrl: string,
  token: string,
  opts?: { bootstrapBase?: string; instances?: Array<{ baseUrl: string }> },
): Promise<string> {
  let requested: URL;
  try {
    requested = new URL(relayBaseUrl);
  } catch {
    throw new Error('invalid relayBaseUrl');
  }
  if (requested.username || requested.password) {
    throw new Error('invalid relayBaseUrl');
  }
  const bootstrapBase = trimSlash(opts?.bootstrapBase ?? await resolveBootstrapBase());
  const instances = opts?.instances ?? await listInstances(bootstrapBase, token);
  const allowed = new Map<string, string>();
  for (const candidate of [bootstrapBase, ...instances.map((i) => i.baseUrl)]) {
    try {
      const u = new URL(candidate);
      if ((u.protocol === 'https:' || u.origin === bootstrapBase) && !u.username && !u.password) {
        allowed.set(u.origin.toLowerCase(), u.origin);
      }
    } catch { /* ignore malformed catalog entry */ }
  }
  const trusted = allowed.get(requested.origin.toLowerCase());
  if (!trusted) {
    throw new Error(`untrusted relay origin: ${requested.origin}`);
  }
  return trusted;
}

/** Download a bot's bundle zip. This is the same artifact the portal's
 *  download button produces — `confirmed=1` skips the interstitial page. */
export async function downloadBundle(
  relayBaseUrl: string,
  botAppId: string,
  opts?: { trustedRelayOrigin?: string; getToken?: () => Promise<string> },
): Promise<Buffer> {
  if (!UUID_RE.test(botAppId)) throw new Error('invalid botAppId');
  const token = opts?.getToken ? await opts.getToken() : await getPortalToken();
  const trustOpts = opts?.trustedRelayOrigin
    ? { bootstrapBase: opts.trustedRelayOrigin, instances: [{ baseUrl: opts.trustedRelayOrigin }] }
    : undefined;
  const trustedBase = await resolveTrustedRelayBase(relayBaseUrl, token, trustOpts);
  const url = new URL(`/portal/bots/${encodeURIComponent(botAppId)}/teams-zip?confirmed=1`, trustedBase);
  const res = await fetch(url, {
    headers: { authorization: `Bearer ${token}` },
    redirect: 'error',
    signal: AbortSignal.timeout(60_000),
  });
  if (!res.ok) {
    if (res.status === 401 && !opts?.getToken) invalidateAzureCliToken(resolvePortalScope());
    const body = await res.text().catch(() => '');
    throw new Error(`bundle download failed: HTTP ${res.status}${body ? ` — ${body.slice(0, 200)}` : ''}`);
  }
  const buf = Buffer.from(await res.arrayBuffer());
  log.info('bundle downloaded', { relayBaseUrl: trustedBase, bot: botAppId.slice(0, 8), bytes: buf.length });
  return buf;
}
