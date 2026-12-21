// Copyright (c) Microsoft Corporation.
// Licensed under the MIT License.

// Azure Management REST calls for bot provisioning.
//
// Authenticated via DefaultAzureCredential — picks up the Web App's assigned
// UAMI (twin-portal-id, pinned via TWIN_UAMI_CLIENT_ID / managedIdentityClientId)
// when RUNNING_ON_AZURE=1, falls back to `az login` credentials locally.
//
// **MUST pin to the UAMI clientId.** The App Service has both a SystemAssigned
// identity AND the twin-portal-id UAMI attached; only the latter is granted
// `Contributor` on the configured resource group (e.g. rg-twin-prod). An un-pinned
// DefaultAzureCredential probes SystemAssigned first and gets
// AuthorizationFailed on UAMI/Bot writes. See provision-shared.ps1.

import { DefaultAzureCredential, ManagedIdentityCredential } from '@azure/identity';
import { randomUUID } from 'node:crypto';

import type { AppConfig } from '../config.js';
import { log } from '../shared/log.js';
import { azureResourceId, parseAzureResourceId, UAMI_RESOURCE_TYPE, BOT_RESOURCE_TYPE, SITE_RESOURCE_TYPE } from '../shared/azure-resource-id.js';

const ARM = 'https://management.azure.com';

// API versions — pin these so behavior is stable.
const API_UAMI = '2023-01-31';
const API_BOTS = '2022-09-15';
const API_WEBAPP = '2023-12-01';

// Pin the MSI clientId from env so DefaultAzureCredential's MSI probe targets
// the twin-portal-id UAMI instead of SystemAssigned. Empty string → behave as
// plain DefaultAzureCredential (local dev with `az login`).
const _uamiClientIdEnv = process.env.TWIN_UAMI_CLIENT_ID ?? '';
const credential = new DefaultAzureCredential(
  _uamiClientIdEnv ? { managedIdentityClientId: _uamiClientIdEnv } : undefined,
);
log.info('[azure-ops] credential init', {
  pinnedUamiClientId: _uamiClientIdEnv || '(none)',
});

async function getArmToken(): Promise<string> {
  const tok = await credential.getToken('https://management.azure.com/.default');
  if (!tok) throw new Error('failed to acquire ARM token');
  return tok.token;
}

class ArmHttpError extends Error {
  constructor(message: string, readonly status: number, readonly code?: string) {
    super(message);
  }
}

export class IdentityBindingAccessError extends ArmHttpError {}

interface AppServiceError {
  error?: AppServiceError;
  code?: string;
  ExtendedCode?: string;
  extendedCode?: string;
  ErrorEntity?: { ExtendedCode?: string };
  errorEntity?: { extendedCode?: string };
  Details?: AppServiceError[];
  details?: AppServiceError[];
}

function hasIdentityAccessError(error?: AppServiceError): boolean {
  // App Service may return Details[].ErrorEntity instead of ARM's error.details.
  const details = error?.Details ?? error?.details;
  return [error, ...(Array.isArray(details) ? details : [])].some(e =>
    e?.code === '04606' || e?.ExtendedCode === '04606' || e?.extendedCode === '04606' ||
    e?.ErrorEntity?.ExtendedCode === '04606' || e?.errorEntity?.extendedCode === '04606');
}

const PRE_CONNECT_CODES = new Set(['ETIMEDOUT', 'ECONNREFUSED', 'EHOSTUNREACH', 'ENETUNREACH', 'EADDRNOTAVAIL']);
const ARM_CONNECT_RETRY_DELAYS_MS = [250, 500, 1000, 2000];

/** Pre-connection transport errors occur before TCP completes; zero HTTP bytes reached ARM, so retrying any method is safe. */
export function isArmConnectError(error: unknown, depth = 0): boolean {
  if (depth > 6 || !(error instanceof Error)) return false;
  const err = error as Error & { code?: unknown; syscall?: unknown; errors?: unknown[] };
  const code = typeof err.code === 'string' ? err.code : '';
  if (code === 'UND_ERR_CONNECT_TIMEOUT' || code === 'ECONNREFUSED') return true;
  if (err.syscall === 'connect' && PRE_CONNECT_CODES.has(code)) return true;
  if (Array.isArray(err.errors) && err.errors.length > 0 && err.errors.every(e => isArmConnectError(e, depth + 1))) return true;
  return err.cause !== undefined && isArmConnectError(err.cause, depth + 1);
}

function errorCauseSummary(error: unknown, depth = 0): string {
  if (depth > 4) return '...';
  if (!(error instanceof Error)) return String(error);
  const e = error as Error & { code?: unknown; syscall?: unknown; errors?: unknown[] };
  const meta = [typeof e.code === 'string' ? e.code : '', typeof e.syscall === 'string' ? `syscall=${e.syscall}` : ''].filter(Boolean).join(' ');
  const head = meta ? `${e.message} (${meta})` : e.message;
  if (Array.isArray(e.errors) && e.errors.length > 0) {
    return `${head} [${e.errors.slice(0, 3).map(inner => errorCauseSummary(inner, depth + 1)).join('; ')}]`;
  }
  return e.cause !== undefined ? `${head} <- ${errorCauseSummary(e.cause, depth + 1)}` : head;
}

export function isArmTimeout(error: unknown): boolean {
  if (error instanceof ArmHttpError) {
    return [408, 504].includes(error.status) ||
      ['OperationTimedOut', 'GatewayTimeout', 'RequestTimeout'].includes(error.code ?? '');
  }
  if (isArmConnectError(error)) return false;
  if (!(error instanceof Error)) return false;
  return error.name === 'TimeoutError' ||
    ['UND_ERR_HEADERS_TIMEOUT', 'UND_ERR_BODY_TIMEOUT', 'ETIMEDOUT'].includes(
      String((error as Error & { code?: string }).code ?? ''),
    ) || (error.cause !== undefined && isArmTimeout(error.cause));
}

export function armUrl(urlPath: string): string {
  const [pathOnly, query = '', extra] = urlPath.split('?');
  if (extra !== undefined || !pathOnly.startsWith('/') || pathOnly.startsWith('//') || pathOnly.includes('\\') || /[\r\n]/.test(urlPath)) {
    throw new Error('Invalid Azure Management path');
  }
  const segments = pathOnly.slice(1).split('/');
  if (segments.length === 0 || segments.some((s) => !s || s === '.' || s === '..' || !/^[A-Za-z0-9_.()-]+$/.test(s))) {
    throw new Error('Invalid Azure Management path');
  }
  const safePath = '/' + segments.map((s) => encodeURIComponent(s)).join('/');
  let safeQuery = '';
  if (query) {
    const params = new URLSearchParams(query);
    const out = new URLSearchParams();
    for (const [k, v] of params.entries()) {
      if (k !== 'api-version' || !/^\d{4}-\d{2}-\d{2}(?:-[A-Za-z0-9]+)?$/.test(v)) {
        throw new Error('Invalid Azure Management query');
      }
      out.append(k, v);
    }
    safeQuery = `?${out.toString()}`;
  }
  const target = new URL(`${safePath}${safeQuery}`, ARM);
  if (target.origin !== ARM) throw new Error('Invalid Azure Management origin');
  return target.href;
}

async function armRequest<T>(method: string, urlPath: string, body?: unknown, timeoutMs?: number): Promise<T> {
  const url = armUrl(urlPath);
  const deadline = Date.now() + 120_000;
  for (let attempt = 1; ; attempt++) {
    const token = await getArmToken();
    const started = Date.now();
    let res: Response;
    try {
      res = await fetch(url, {
        method,
        headers: {
          Authorization: `Bearer ${token}`,
          'Content-Type': 'application/json',
        },
        body: body === undefined ? undefined : JSON.stringify(body),
        redirect: 'error',
        ...(timeoutMs ? { signal: AbortSignal.timeout(timeoutMs) } : {}),
      });
    } catch (error) {
      const ms = Date.now() - started;
      const cause = errorCauseSummary(error);
      const delayMs = ARM_CONNECT_RETRY_DELAYS_MS[attempt - 1] ?? 2000;
      if (isArmConnectError(error) && attempt < 5 && Date.now() + delayMs <= deadline) {
        log.warn('[azure-ops] ARM connect failed; retrying same request', {
          method, path: urlPath.split('?')[0].slice(-80), attempt, ms, delayMs, cause,
        });
        await new Promise(resolve => setTimeout(resolve, delayMs));
        continue;
      }
      log.warn('[azure-ops] ARM transport error', {
        method, path: urlPath.split('?')[0].slice(-80), attempt, ms, cause,
      });
      throw error;
    }
    const ms = Date.now() - started;
    if (!res.ok) {
      const text = await res.text().catch(() => '');
      let response: AppServiceError | undefined;
      try { response = JSON.parse(text); } catch { /* ARM can return an HTML gateway error. */ }
      const code = response?.error?.code;
      if (res.status === 400 && method === 'PATCH' &&
          urlPath.toLowerCase().includes(`/providers/${SITE_RESOURCE_TYPE.toLowerCase()}/`) &&
          (hasIdentityAccessError(response) || hasIdentityAccessError(response?.error))) {
        log.warn('[azure-ops] App Service identity access failed', {
          method, path: urlPath.split('?')[0], status: res.status, ms, extendedCode: '04606', requestId: res.headers.get('x-ms-request-id'),
        });
        throw new IdentityBindingAccessError('App Service could not access a managed identity (04606)', res.status, code);
      }
      log.warn('[azure-ops] ARM error', { method, path: urlPath.split('?')[0].slice(-80), status: res.status, ms, body: text.slice(0, 4000) });
      const delayMs = armRetryDelayMs(res.headers, text, attempt);
      if (res.status === 429 && attempt < 5 && Date.now() + delayMs <= deadline) {
        log.warn('[azure-ops] ARM throttled; retrying same request', { method, path: urlPath.split('?')[0], attempt, delayMs });
        await new Promise(resolve => setTimeout(resolve, delayMs));
        continue;
      }
      throw new ArmHttpError(`ARM ${method} ${urlPath} -> ${res.status}: ${text.slice(0, 4000)}`, res.status, code);
    }
    log.info('[azure-ops] ARM ok', { method, path: urlPath.split('?')[0].slice(-80), status: res.status, ms });
    if (res.status === 204) return undefined as unknown as T;
    // Some PATCH ops on App Service return no body.
    const text = await res.text();
    if (!text) return undefined as unknown as T;
    return JSON.parse(text) as T;
  }
}

export function armRetryDelayMs(headers: Headers, body: string, attempt: number): number {
  const milliseconds = headers.get('x-ms-retry-after-ms');
  if (milliseconds !== null && /^\d+$/.test(milliseconds)) return Number(milliseconds);
  const retryAfter = headers.get('retry-after');
  if (retryAfter !== null) {
    if (/^\d+$/.test(retryAfter)) return Number(retryAfter) * 1000;
    const date = Date.parse(retryAfter);
    if (Number.isFinite(date)) return Math.max(0, date - Date.now());
  }
  const match = /retry after (\d+) seconds?/i.exec(body);
  return match ? Number(match[1]) * 1000 : Math.min(1000 * 2 ** (attempt - 1), 10_000);
}

export interface CreatedUami {
  /** Resource id /subscriptions/.../userAssignedIdentities/<name> */
  id: string;
  /** clientId == botId. */
  clientId: string;
  principalId: string;
  name: string;
}

export interface ResourcePlacement { resourceGroup: string; location: string }

async function deleteArmResource(path: string): Promise<void> {
  try { await armRequest('DELETE', path); }
  catch (error) {
    if (!(error instanceof ArmHttpError) || error.status !== 404) throw error;
    log.info('[azure-ops] resource already absent', { path: path.split('?')[0] });
  }
}

export interface CreatedBot {
  id: string;
  name: string;
  endpoint: string;
}

export interface UamiRefreshResult {
  ok: boolean;
  clientId: string;
  /** ms-since-epoch expiry of the minted token, when ok. */
  expiresOnTimestamp?: number;
  error?: string;
}

/** Only a timed-out PATCH is ambiguous; never issue another PATCH while it may still be applying. */
export async function assignIdentityWithPolling(ops: {
  patch: () => Promise<unknown>;
  isAttached: (timeoutMs: number) => Promise<boolean>;
  now?: () => number;
  sleep?: (ms: number) => Promise<void>;
}): Promise<void> {
  try {
    await ops.patch();
    return;
  } catch (error) {
    if (!isArmTimeout(error)) throw error;
    log.warn('[azure-ops] identity PATCH timed out; checking binding for up to 15 minutes');
  }
  const now = ops.now ?? Date.now;
  const sleep = ops.sleep ?? ((ms: number) => new Promise<void>(resolve => setTimeout(resolve, ms)));
  const startedAt = now();
  const deadline = startedAt + 15 * 60_000;
  for (let attempt = 1; attempt <= 15; attempt++) {
    await sleep(Math.max(0, startedAt + attempt * 60_000 - now()));
    if (now() >= deadline) break;
    try {
      if (await ops.isAttached(Math.min(30_000, deadline - now()))) {
        log.info('[azure-ops] identity binding confirmed after PATCH timeout', { attempt });
        return;
      }
    } catch (error) {
      if (!isArmTimeout(error)) throw error;
      log.warn('[azure-ops] identity binding query timed out', { attempt });
    }
  }
  throw new Error('Identity binding was not confirmed within 15 minutes after PATCH timed out. Check the Azure resource before retrying.');
}

export class AzureOps {
  constructor(private cfg: AppConfig) {}

  async providerPlacement(resourceId?: string): Promise<ResourcePlacement> {
    if (!resourceId) return { resourceGroup: this.cfg.azureResourceGroup, location: this.cfg.azureRegion };
    const target = parseAzureResourceId(resourceId, SITE_RESOURCE_TYPE, this.cfg.azureSubscriptionId);
    const app = await armRequest<{ location: string }>('GET', `${resourceId}?api-version=${API_WEBAPP}`, undefined, 30_000);
    if (typeof app.location !== 'string' || !app.location.trim()) throw new Error('Provider App Service has no location');
    return { resourceGroup: target.resourceGroup, location: app.location.replace(/\s/g, '').toLowerCase() };
  }

  botResourceId(name: string, resourceGroup = this.cfg.azureResourceGroup): string {
    return azureResourceId(this.cfg.azureSubscriptionId, resourceGroup, BOT_RESOURCE_TYPE, name);
  }

  private ownedResourceId(type: string, name: string, storedId?: string): string {
    const id = storedId || azureResourceId(this.cfg.azureSubscriptionId, this.cfg.azureResourceGroup, type, name);
    const parsed = parseAzureResourceId(id, type, this.cfg.azureSubscriptionId);
    if (parsed.name.toLowerCase() !== name.toLowerCase()) throw new Error('Stored resource ID does not match resource name');
    return id;
  }

  async identityAttached(uamiResourceId: string, webAppResourceId?: string): Promise<boolean> {
    const path = webAppResourceId ?? await this.thisWebAppPath();
    const app = await armRequest<{ identity?: { userAssignedIdentities?: Record<string, unknown> } }>(
      'GET', `${path}?api-version=${API_WEBAPP}`, undefined, 30_000);
    return Object.entries(app.identity?.userAssignedIdentities ?? {})
      .some(([id, value]) => id.toLowerCase() === uamiResourceId.toLowerCase() && value != null);
  }

  /** Caller serializes management operations. Use additive/null PATCH, never replace the identity list. */
  async setIdentityBinding(uamiResourceId: string, attached: boolean, webAppResourceId?: string): Promise<void> {
    const path = webAppResourceId ?? await this.thisWebAppPath();
    const app = await armRequest<{ identity?: { type?: string; userAssignedIdentities?: Record<string, unknown> } }>(
      'GET', `${path}?api-version=${API_WEBAPP}`, undefined, 30_000);
    const identities = Object.entries(app.identity?.userAssignedIdentities ?? {}).filter(([, value]) => value != null);
    const exists = identities.some(([id]) => id.toLowerCase() === uamiResourceId.toLowerCase());
    if (exists === attached) {
      log.info('[azure-ops] identity already reconciled', { webAppResourceId: path, uamiResourceId, attached });
      return;
    }
    const system = app.identity?.type?.includes('SystemAssigned') === true;
    const hasUsers = attached || identities.some(([id]) => id.toLowerCase() !== uamiResourceId.toLowerCase());
    const type = system ? (hasUsers ? 'SystemAssigned, UserAssigned' : 'SystemAssigned') : (hasUsers ? 'UserAssigned' : 'None');
    // The last removal must drop UserAssigned and omit the identity-ID map.
    // ARM rejects both a map without UserAssigned and UserAssigned with no IDs.
    const identity = hasUsers ? { type, userAssignedIdentities: { [uamiResourceId]: attached ? {} : null } } : { type };
    await assignIdentityWithPolling({
      patch: () => armRequest('PATCH', `${path}?api-version=${API_WEBAPP}`, {
        identity,
      }, 60_000),
      isAttached: async () => await this.identityAttached(uamiResourceId, path) === attached,
    });
    // ARM can accept a PATCH before applying it. Do not advance durable routing on acceptance alone.
    for (let attempt = 0; attempt < 12; attempt++) {
      if (await this.identityAttached(uamiResourceId, path) === attached) {
        log.info('[azure-ops] identity binding confirmed', { webAppResourceId: path, uamiResourceId, attached });
        return;
      }
      await new Promise(resolve => setTimeout(resolve, 5000));
    }
    throw new Error(`Identity ${attached ? 'attachment' : 'detachment'} not confirmed; reconcile before retrying`);
  }

  async probeConnectorIdentity(clientId: string): Promise<void> {
    const credential = new ManagedIdentityCredential({ clientId });
    const token = await credential.getToken('https://api.botframework.com/.default', { abortSignal: AbortSignal.timeout(30_000) });
    if (!token || decodeTokenAppId(token.token)?.toLowerCase() !== clientId.toLowerCase()) {
      throw new Error('Local Connector token identity does not match requested bot');
    }
    log.info('[azure-ops] local Connector identity ready', { clientId, expiresOnTimestamp: token.expiresOnTimestamp });
  }

  async createUami(name: string, placement: ResourcePlacement = { resourceGroup: this.cfg.azureResourceGroup, location: this.cfg.azureRegion }): Promise<CreatedUami> {
    const path = `${azureResourceId(this.cfg.azureSubscriptionId, placement.resourceGroup, UAMI_RESOURCE_TYPE, name)}?api-version=${API_UAMI}`;
    type Resp = { id: string; name: string; properties: { clientId: string; principalId: string } };
    const r = await armRequest<Resp>('PUT', path, {
      location: placement.location,
      tags: { managedBy: 'twin-relay-portal' },
    });
    return { id: r.id, name: r.name, clientId: r.properties.clientId, principalId: r.properties.principalId };
  }

  async deleteUami(name: string, resourceId?: string): Promise<void> {
    const path = `${this.ownedResourceId(UAMI_RESOURCE_TYPE, name, resourceId)}?api-version=${API_UAMI}`;
    await deleteArmResource(path);
  }

  /**
   * Add a user-assigned identity to this Web App (so the relay's outbound
   * adapter can mint Bot Framework tokens as that bot identity).
   */
  async assignIdentityToThisWebApp(uamiResourceId: string): Promise<void> {
    const path = await this.thisWebAppPath();
    // PATCH with `identity.userAssignedIdentities: { <id>: {} }` adds without removing existing.
    await assignIdentityWithPolling({
      patch: () => armRequest('PATCH', `${path}?api-version=${API_WEBAPP}`, {
        identity: {
          type: 'SystemAssigned, UserAssigned',
          userAssignedIdentities: { [uamiResourceId]: {} },
        },
      }, 60_000),
      isAttached: async (timeoutMs) => {
        const app = await armRequest<{
          identity?: { userAssignedIdentities?: Record<string, unknown> };
        }>('GET', `${path}?api-version=${API_WEBAPP}`, undefined, timeoutMs);
        return Object.entries(app.identity?.userAssignedIdentities ?? {})
          .some(([id, value]) => id.toLowerCase() === uamiResourceId.toLowerCase() && value != null);
      },
    });
    log.info('[azure-ops] assigned UAMI to Web App', { uami: uamiResourceId.slice(-30) });
  }

  /**
   * Remove a user-assigned identity from this Web App.
   * Note: the PATCH payload needs the identity set to null to remove.
   */
  async unassignIdentityFromThisWebApp(uamiResourceId: string): Promise<void> {
    const path = await this.thisWebAppPath();
    await armRequest('PATCH', `${path}?api-version=${API_WEBAPP}`, {
      identity: {
        type: 'SystemAssigned, UserAssigned',
        userAssignedIdentities: { [uamiResourceId]: null },
      },
    });
    log.info('[azure-ops] unassigned UAMI from Web App', { uami: uamiResourceId.slice(-30) });
  }

  /**
   * Azure Bot resource with UserAssignedMSI identity type — the
   * outbound bot mints tokens via that UAMI.
   */
  async createAzureBot(input: {
    botName: string;
    displayName: string;
    botAppId: string;
    msiResourceId: string;
    endpoint: string;
    iconColor: Buffer;
  }): Promise<CreatedBot> {
    // The new UAMI captures creation placement; never consult the current default again.
    const placement = parseAzureResourceId(input.msiResourceId, UAMI_RESOURCE_TYPE, this.cfg.azureSubscriptionId);
    const path = `${this.botResourceId(input.botName, placement.resourceGroup)}?api-version=${API_BOTS}`;
    const body = {
      location: 'global',
      sku: { name: 'F0' },
      kind: 'azurebot',
      properties: {
        displayName: input.displayName,
        // Bot Service uploads inline PNGs to its own CDN and returns the hosted URL.
        iconUrl: `data:image/png;base64,${input.iconColor.toString('base64')}`,
        endpoint: input.endpoint,
        msaAppId: input.botAppId,
        msaAppType: 'UserAssignedMSI',
        msaAppTenantId: this.cfg.tenantId,
        msaAppMSIResourceId: input.msiResourceId,
        isStreamingSupported: false,
        schemaTransformationVersion: '1.3',
      },
      tags: { managedBy: 'twin-relay-portal' },
    };
    type Resp = { id: string; name: string; properties: { endpoint: string } };
    const r = await armRequest<Resp>('PUT', path, body);
    return { id: r.id, name: r.name, endpoint: r.properties.endpoint };
  }

  async updateAzureBot(input: {
    botName: string;
    resourceId?: string;
    displayName: string;
    iconColor: Buffer;
    iconUrlOverride?: string;
  }): Promise<{ previousDisplayName: string; previousIconUrl?: string }> {
    const path = `${this.ownedResourceId(BOT_RESOURCE_TYPE, input.botName, input.resourceId)}?api-version=${API_BOTS}`;
    type BotResource = {
      location?: string;
      properties: {
        displayName: string;
        iconUrl?: string;
        endpoint: string;
        msaAppId: string;
        msaAppType?: string;
        msaAppTenantId?: string;
        msaAppMSIResourceId?: string;
        isStreamingSupported?: boolean;
        schemaTransformationVersion?: string;
      };
    };
    const existing = await armRequest<BotResource>('GET', path, undefined, 30_000);
    const props = existing.properties;
    const iconUrl = input.iconUrlOverride ?? `data:image/png;base64,${input.iconColor.toString('base64')}`;
    await armRequest('PATCH', path, {
      location: existing.location || 'global',
      properties: {
        displayName: input.displayName,
        iconUrl,
        endpoint: props.endpoint,
        msaAppId: props.msaAppId,
        ...(props.msaAppType ? { msaAppType: props.msaAppType } : {}),
        ...(props.msaAppTenantId ? { msaAppTenantId: props.msaAppTenantId } : {}),
        ...(props.msaAppMSIResourceId ? { msaAppMSIResourceId: props.msaAppMSIResourceId } : {}),
        ...(props.isStreamingSupported !== undefined ? { isStreamingSupported: props.isStreamingSupported } : {}),
        ...(props.schemaTransformationVersion ? { schemaTransformationVersion: props.schemaTransformationVersion } : {}),
      },
    }, 60_000);
    return { previousDisplayName: props.displayName, previousIconUrl: props.iconUrl };
  }

  async deleteAzureBot(botName: string, resourceId?: string): Promise<void> {
    const path = `${this.ownedResourceId(BOT_RESOURCE_TYPE, botName, resourceId)}?api-version=${API_BOTS}`;
    await deleteArmResource(path);
  }

  /** Enable Teams channel on the Azure Bot. */
  async enableTeamsChannel(botName: string, resourceId?: string): Promise<void> {
    const path = `${this.ownedResourceId(BOT_RESOURCE_TYPE, botName, resourceId)}/channels/MsTeamsChannel?api-version=${API_BOTS}`;
    await armRequest('PUT', path, {
      location: 'global',
      properties: {
        channelName: 'MsTeamsChannel',
        properties: {
          isEnabled: true,
          acceptedTerms: true,
        },
      },
    });
  }

  /**
   * After creating a UAMI we typically need it to be invocable by the
   * Web App's outbound code path. The Web App also needs Reader on the UAMI
   * — adding the UAMI as a user-assigned identity on the Web App handles
   * this implicitly (Azure RBAC). So this method is a no-op placeholder
   * for now; if we later need explicit role assignments, they go here.
   */
  async ensureWebAppCanUseUami(_uamiResourceId: string): Promise<void> {
    // intentionally empty — see comment.
  }

  /**
   * Refresh a bot's user-assigned identity activity by minting an ARM token
   * AS it (by clientId).
   *
   * Why: bot UAMIs carry ZERO RBAC — they exist only to mint Bot Framework
   * connector tokens (`api.botframework.com`), which are NOT surfaced in
   * Entra's managed-identity sign-in logs. So every bot UAMI shows "no
   * activity" and trips the "remove unused managed identities" recommendation,
   * however busy the bot actually is.
   *
   * Acquiring a token for an Entra-LOGGED resource (ARM) refreshes that
   * activity timestamp. Token issuance is authentication and is independent of
   * RBAC (we never use the token against ARM — only its issuance matters).
   * IMDS can only mint it while the identity is attached to THIS Web App,
   * which the portal guarantees via assignIdentityToThisWebApp.
   *
   * Best-effort: returns `{ ok:false, error }` instead of throwing. On a
   * freshly-attached identity IMDS may fail until the assignment propagates —
   * use {@link refreshUamiActivityWithRetry} for the provisioning path.
   */
  async refreshUamiActivity(clientId: string): Promise<UamiRefreshResult> {
    try {
      const cred = new ManagedIdentityCredential({ clientId });
      const tok = await cred.getToken('https://management.azure.com/.default');
      if (!tok?.token) return { ok: false, clientId, error: 'no token returned' };
      // App Service hands back a *fallback* identity's token (system-assigned
      // or another attached UAMI) when the requested clientId isn't actually
      // attached to this Web App — getToken succeeds but refreshes the WRONG
      // identity. Verify the minted token's own `appid` matches what we asked
      // for; only then did we genuinely refresh THIS bot's UAMI.
      const mintedAppId = decodeTokenAppId(tok.token);
      if (mintedAppId && mintedAppId.toLowerCase() !== clientId.toLowerCase()) {
        log.warn('[azure-ops] uami activity refresh identity mismatch', { clientId, mintedAppId });
        return {
          ok: false,
          clientId,
          error: `identity not attached to this relay (minted token was for ${mintedAppId})`,
        };
      }
      log.info('[azure-ops] uami activity refresh ok', {
        clientId,
        mintedAppId: mintedAppId ?? '(undecodable)',
        expiresOn: new Date(tok.expiresOnTimestamp).toISOString(),
      });
      return { ok: true, clientId, expiresOnTimestamp: tok.expiresOnTimestamp };
    } catch (err) {
      const error = (err as Error).message;
      log.warn('[azure-ops] uami activity refresh failed', { clientId, error });
      return { ok: false, clientId, error };
    }
  }

  /**
   * {@link refreshUamiActivity} with bounded retry, for use right after a UAMI
   * is created + assigned to the Web App — IMDS propagation of a newly-attached
   * identity can lag by tens of seconds.
   */
  async refreshUamiActivityWithRetry(
    clientId: string,
    opts?: { attempts?: number; delayMs?: number },
  ): Promise<UamiRefreshResult & { attempts: number }> {
    const attempts = opts?.attempts ?? 6;
    const delayMs = opts?.delayMs ?? 7500;
    let last: UamiRefreshResult = { ok: false, clientId, error: 'no attempt made' };
    for (let i = 1; i <= attempts; i++) {
      last = await this.refreshUamiActivity(clientId);
      if (last.ok) return { ...last, attempts: i };
      if (i < attempts) await new Promise((r) => setTimeout(r, delayMs));
    }
    return { ...last, attempts };
  }

  // ---- private helpers ----

  private async thisWebAppPath(): Promise<string> {
    // The Web App that runs this code. App Service injects WEBSITE_RESOURCE_GROUP
    // + WEBSITE_SITE_NAME; we read those (or fall back to env vars). Locally
    // we just throw — local dev shouldn't call this method.
    const rg = process.env.WEBSITE_RESOURCE_GROUP ?? process.env.TWIN_SELF_RG;
    const site = process.env.WEBSITE_SITE_NAME ?? process.env.TWIN_SELF_SITE;
    if (!rg || !site) {
      throw new Error('cannot determine self web app: set WEBSITE_RESOURCE_GROUP + WEBSITE_SITE_NAME or TWIN_SELF_RG + TWIN_SELF_SITE');
    }
    return `/subscriptions/${this.cfg.azureSubscriptionId}` +
      `/resourceGroups/${rg}` +
      `/providers/Microsoft.Web/sites/${site}`;
  }
}

/**
 * Best-effort decode of a JWT's `appid` claim (the app/client id the token was
 * issued to). ARM tokens are v1, so a managed-identity token's `appid` == the
 * identity's clientId. No signature check — we only self-inspect a token we
 * just minted, to confirm the platform signed us in as the identity we asked
 * for. Returns undefined if the token can't be parsed.
 */
export function decodeTokenAppId(jwt: string): string | undefined {
  try {
    const payload = jwt.split('.')[1];
    if (!payload) return undefined;
    const b64 = payload.replace(/-/g, '+').replace(/_/g, '/');
    const pad = b64.length % 4 === 0 ? '' : '='.repeat(4 - (b64.length % 4));
    const json = Buffer.from(b64 + pad, 'base64').toString('utf8');
    const claims = JSON.parse(json) as { appid?: string; azp?: string };
    return claims.appid ?? claims.azp;
  } catch {
    return undefined;
  }
}

/** Generate a stable, unique-ish UAMI name for a given owner. */
export function uamiNameFor(ownerUpnLocal: string): string {
  // Strip domain, lower, keep alphanum + '-', truncate.
  const stem = ownerUpnLocal.toLowerCase().replace(/[^a-z0-9-]/g, '-').slice(0, 30);
  const suffix = randomUUID().replace(/-/g, '').slice(0, 6);
  return `twin-${stem}-${suffix}-id`;
}

export function azureBotNameFor(ownerUpnLocal: string): string {
  const stem = ownerUpnLocal.toLowerCase().replace(/[^a-z0-9-]/g, '-').slice(0, 30);
  const suffix = randomUUID().replace(/-/g, '').slice(0, 6);
  return `twin-${stem}-${suffix}-bot`;
}
