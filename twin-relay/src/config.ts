// Copyright (c) Microsoft Corporation.
// Licensed under the MIT License.

// Centralized env config. All envs read here so callers see a single, typed view.

import { log } from './shared/log.js';

export interface PeerConfig {
  audience: string;
  inboundAudience: string;
}

export interface AppConfig {
  /** HTTP port */
  port: number;

  /** AAD tenant ID — single tenant for the relay/portal. */
  tenantId: string;

  /** AAD app reg appId — same one for WS auth and portal sign-in. */
  appRegClientId: string;

  /** Scope required on /twin WS tokens (default 'twin.connect'). */
  twinScope: string;
  /** Default-off acceptance of native WAM OIDC credentials on /twin. */
  wamOidcEnabled: boolean;

  /** Optional Peer auth channel. Service URLs and exact-scope routes are durable Relay settings. */
  peer?: PeerConfig;

  /** Expose Peer Network UI and eligibility (TWIN_PEER_ENABLED === 'true'). Defaults false in OSS. */
  peerEnabled?: boolean;

  /** Public base URL of this Web App (e.g. https://my-twin-relay.azurewebsites.net). */
  publicBaseUrl: string;

  /** Optional public origin for client installers, version metadata and bundles. */
  agentDistributionUrl?: string;

  /** Azure subscription that hosts per-user bot resources. */
  azureSubscriptionId: string;

  /** Resource group where per-user UAMI + Azure Bot resources are created. */
  azureResourceGroup: string;

  /** Azure region for new per-user resources (matches RG region). */
  azureRegion: string;

  /** True when running on Azure App Service; used to choose data paths. */
  runningOnAzure: boolean;

  /** Where the registry sqlite db lives. */
  registryDbPath: string;

  /** Process-ephemeral cookie/WAM signing key generated with CSPRNG on startup. */
  cookieSecret: string;

  /**
   * Client ID of the User-Assigned Managed Identity used to mint federated
   * client_assertion JWTs during portal sign-in (avoids needing a client secret
   * on the app registration). Required when running on Azure.
   */
  uamiClientId: string;

  /**
   * Admin entries — anyone in this list bypasses the creator allowlist and
   * sees the full fleet + admin ops. Entries accept the same three formats as
   * the creator allowlist:
   *   - work email (`user@contoso.com`)
   *   - domain wildcard (`*@contoso.com`)
   *   - AAD object id (uuid)
   *
   * Env: TWIN_ADMINS (comma-separated). Requires a Web App restart to take
   * effect — admin grants are sensitive enough that we don't want them
   * mutable via the UI.
   */
  admins: string[];

  /**
   * Bootstrap seed for the creator allowlist. Only consulted when the
   * portal-settings.json file doesn't yet exist on disk — after first boot
   * the file is authoritative and admins edit it from the /portal/admin/settings
   * page. Env var: TWIN_ALLOWED_CREATOR_OIDS (legacy name, accepts emails too).
   */
  creatorBootstrap: string[];

  /** Path to the portal settings file (allowed creators, etc.). */
  settingsPath: string;

  /**
   * When true (default), the relay replies to the sender with a "your bot is
   * offline — we'll auto-retry for the next N minutes" notice the moment an
   * inbound user message is buffered because the owner's laptop is offline (the
   * message itself stays buffered and is auto-delivered on reconnect within
   * BUFFER_TTL_MS). Opt out by setting env TWIN_OFFLINE_NOTICE to `off`/`0`/
   * `false` — no redeploy needed, just an App Service setting + restart.
   */
  offlineNotice: boolean;
  creatorSelfEnrollmentEnabled?: boolean;

}

export function resolvePeerEnabled(env: NodeJS.ProcessEnv = process.env): boolean {
  return env.TWIN_PEER_ENABLED === 'true';
}

export function resolvePeerConfig(env: NodeJS.ProcessEnv): PeerConfig | undefined {
  const names = [
    'TWIN_PEER_AUDIENCE',
    'TWIN_PEER_RELAY_AUDIENCE',
  ] as const;
  const values = names.map((name) => env[name]?.trim() ?? '');
  if (values.every((value) => value === '')) return undefined;
  const missing = names.filter((_name, index) => !values[index]);
  if (missing.length > 0) throw new Error(`missing required peer env ${missing.join(', ')}`);

  if (
    values[0].length > 512 ||
    values[1].length > 512 ||
    /[\u0000-\u0020\u007f]/.test(values[0]) ||
    /[\u0000-\u0020\u007f]/.test(values[1])
  ) {
    throw new Error('TWIN_PEER audience is invalid');
  }
  return {
    audience: values[0],
    inboundAudience: values[1],
  };
}

export function resolveAgentDistributionUrl(env: NodeJS.ProcessEnv = process.env): string | undefined {
  const source = env.TWIN_AGENT_DISTRIBUTION_URL?.trim() ?? '';
  if (!source || source === 'local') return undefined;
  const message = 'TWIN_AGENT_DISTRIBUTION_URL must be a different HTTPS origin (no path, credentials, query or fragment), or local';
  if (!URL.canParse(source)) throw new Error(message);
  const url = new URL(source);
  if (url.protocol !== 'https:' || url.pathname !== '/' || url.username || url.password || url.search || url.hash
    || (env.TWIN_PUBLIC_BASE_URL && url.origin === new URL(env.TWIN_PUBLIC_BASE_URL).origin)) {
    throw new Error(message);
  }
  return url.origin;
}

export function loadConfig(): AppConfig {
  const must = (name: string): string => {
    const v = process.env[name];
    if (!v || v.length === 0) throw new Error(`missing required env ${name}`);
    return v;
  };
  const opt = (name: string, fallback: string): string =>
    (process.env[name] && process.env[name]!.length > 0 ? process.env[name]! : fallback);

  const runningOnAzure = process.env.RUNNING_ON_AZURE === '1';
  const tenantId = must('TWIN_AAD_TENANT_ID');
  const appRegClientId = must('TWIN_AAD_AUDIENCE');
  const peer = resolvePeerConfig(process.env);

  const creatorBootstrap = (process.env.TWIN_ALLOWED_CREATOR_OIDS ?? '')
    .split(',')
    .map((s) => s.trim())
    .filter((s) => s.length > 0);

  if ((process.env.TWIN_COOKIE_SECRET ?? '').trim()) {
    log.warn('[config] TWIN_COOKIE_SECRET is deprecated and ignored; using process-ephemeral signing key');
  }

  return {
    port: Number(process.env.PORT ?? 3978),
    tenantId,
    appRegClientId,
    twinScope: opt('TWIN_AAD_REQUIRED_SCOPE', 'twin.connect'),
    wamOidcEnabled: process.env.TWIN_WAM_OIDC_ENABLED === 'true',
    peer,
    peerEnabled: resolvePeerEnabled(process.env),
    publicBaseUrl: must('TWIN_PUBLIC_BASE_URL'),
    agentDistributionUrl: resolveAgentDistributionUrl(),
    azureSubscriptionId: must('TWIN_AZURE_SUBSCRIPTION_ID'),
    azureResourceGroup: must('TWIN_AZURE_RESOURCE_GROUP'),
    azureRegion: opt('TWIN_AZURE_REGION', 'eastus2'),
    runningOnAzure,
    registryDbPath: opt(
      'TWIN_REGISTRY_DB_PATH',
      runningOnAzure ? '/home/data/registry.json' : './data/registry.json',
    ),
    settingsPath: opt(
      'TWIN_SETTINGS_PATH',
      runningOnAzure ? '/home/data/portal-settings.json' : './data/portal-settings.json',
    ),
    cookieSecret: defaultCookieSecret(),
    uamiClientId: opt('TWIN_UAMI_CLIENT_ID', ''),
    creatorSelfEnrollmentEnabled: process.env.TWIN_CREATOR_SELF_ENROLLMENT_ENABLED === 'true',
    offlineNotice: !['off', '0', 'false', 'no'].includes(
      (process.env.TWIN_OFFLINE_NOTICE ?? 'on').trim().toLowerCase(),
    ),
    admins: (process.env.TWIN_ADMINS ?? '')
      .split(',')
      .map((s) => s.trim())
      .filter((s) => s.length > 0)
      .map((s) => s.toLowerCase()),
    creatorBootstrap,
  };
}

function defaultCookieSecret(): string {
  // Stable-per-process CSPRNG signing key. Avoiding a persisted secret keeps
  // cloud relays secretless; sessions re-authenticate after a worker restart.
  const buf = new Uint8Array(32);
  crypto.getRandomValues(buf);
  return Buffer.from(buf).toString('base64url');
}
