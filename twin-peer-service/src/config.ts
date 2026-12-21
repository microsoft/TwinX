// Copyright (c) Microsoft Corporation.
// Licensed under the MIT License.

export interface PeerConfig {
  port: number;
  publicUrl: string;
  tenantId: string;
  audience: string;
  allowedRelayOids: string[];
  allowedRelayOrigins: string[];
  relayOriginsByOid: Record<string, string[]>;
  legacyRelayOids: string[];
  jwksUri?: string;
  tablesEndpoint: string;
  tablePrefix: string;
  relayAudience: string;
  sendOwnerOid: boolean;
  managedIdentityClientId?: string;
  maxAttempts: number;
  baseRetryMs: number;
  maxRetryMs: number;
  messageTtlMs: number;
  workerIntervalMs: number;
  workerBatchSize: number;
  deliveryLeaseMs: number;
  maxMessageChars: number;
}

function required(env: NodeJS.ProcessEnv, name: string): string {
  const value = env[name]?.trim();
  if (!value) throw new Error(`${name} is required`);
  return value;
}

function integer(
  env: NodeJS.ProcessEnv,
  name: string,
  fallback: number,
  minimum: number,
): number {
  const raw = env[name];
  const value = raw === undefined ? fallback : Number(raw);
  if (!Number.isSafeInteger(value) || value < minimum) {
    throw new Error(`${name} must be an integer >= ${minimum}`);
  }
  return value;
}

function url(value: string, name: string): string {
  let parsed: URL;
  try {
    parsed = new URL(value);
  } catch {
    throw new Error(`${name} must be an absolute URL`);
  }
  if (parsed.protocol !== 'https:') throw new Error(`${name} must use HTTPS`);
  return parsed.toString().replace(/\/$/, '');
}

export function loadConfig(env: NodeJS.ProcessEnv = process.env): PeerConfig {
  const tablePrefix = required(env, 'PEER_TABLE_PREFIX');
  if (!/^[A-Za-z][A-Za-z0-9]{2,40}$/.test(tablePrefix)) {
    throw new Error(
      'PEER_TABLE_PREFIX must start with a letter and contain 3-41 alphanumeric characters',
    );
  }
  const allowedRelayOids = required(env, 'PEER_ALLOWED_RELAY_OIDS')
    .split(',')
    .map((value) => value.trim().toLowerCase())
    .filter(Boolean);
  if (
    allowedRelayOids.length === 0 ||
    allowedRelayOids.some((value) =>
      !/^[0-9a-f]{8}(?:-[0-9a-f]{4}){3}-[0-9a-f]{12}$/.test(value))
  ) {
    throw new Error('PEER_ALLOWED_RELAY_OIDS must contain AAD object IDs');
  }
  const allowedRelayOrigins = required(env, 'PEER_ALLOWED_RELAY_ORIGINS')
    .split(',')
    .map((value) => url(value.trim(), 'PEER_ALLOWED_RELAY_ORIGINS'))
    .map((value) => new URL(value).origin);
  let relayOriginsByOid: Record<string, string[]>;
  const relayBindingsJson = env.PEER_RELAY_BINDINGS_B64?.trim()
    ? Buffer.from(env.PEER_RELAY_BINDINGS_B64.trim(), 'base64').toString('utf8')
    : env.PEER_RELAY_BINDINGS_JSON?.trim();
  if (relayBindingsJson) {
    let parsed: unknown;
    try {
      parsed = JSON.parse(relayBindingsJson);
    } catch {
      throw new Error('PEER_RELAY_BINDINGS_JSON must be valid JSON');
    }
    if (!parsed || typeof parsed !== 'object' || Array.isArray(parsed)) {
      throw new Error('PEER_RELAY_BINDINGS_JSON must be an object');
    }
    relayOriginsByOid = {};
    for (const [rawOid, rawOrigins] of Object.entries(parsed)) {
      const oid = rawOid.toLowerCase();
      if (!allowedRelayOids.includes(oid) || !Array.isArray(rawOrigins) || rawOrigins.length === 0) {
        throw new Error('PEER_RELAY_BINDINGS_JSON contains an unknown relay or empty origin list');
      }
      const origins = rawOrigins.map((value) =>
        new URL(url(String(value), 'PEER_RELAY_BINDINGS_JSON')).origin);
      if (origins.some((origin) => !allowedRelayOrigins.includes(origin))) {
        throw new Error('PEER_RELAY_BINDINGS_JSON origin is not allowlisted');
      }
      relayOriginsByOid[oid] = [...new Set(origins)];
    }
    if (allowedRelayOids.some((oid) => !relayOriginsByOid[oid])) {
      throw new Error('PEER_RELAY_BINDINGS_JSON must bind every allowed relay OID');
    }
    const boundOrigins = Object.values(relayOriginsByOid).flat();
    if (new Set(boundOrigins).size !== boundOrigins.length) {
      throw new Error('PEER_RELAY_BINDINGS_JSON must bind each origin to exactly one relay OID');
    }
  } else if (allowedRelayOids.length === 1 && allowedRelayOrigins.length === 1) {
    relayOriginsByOid = { [allowedRelayOids[0]]: [allowedRelayOrigins[0]] };
  } else {
    throw new Error('PEER_RELAY_BINDINGS_JSON is required for multiple relays or origins');
  }
  const legacyRelayOids = (env.PEER_LEGACY_RELAY_OIDS ?? '')
    .split(',')
    .map((value) => value.trim().toLowerCase())
    .filter(Boolean);
  if (legacyRelayOids.some((value) =>
    !/^[0-9a-f]{8}(?:-[0-9a-f]{4}){3}-[0-9a-f]{12}$/.test(value))
  ) {
    throw new Error('PEER_LEGACY_RELAY_OIDS must contain AAD object IDs');
  }
  const sendOwnerOid = (env.PEER_SEND_OWNER_OID ?? 'false').trim().toLowerCase();
  if (sendOwnerOid !== 'true' && sendOwnerOid !== 'false') {
    throw new Error('PEER_SEND_OWNER_OID must be true or false');
  }
  const tenantId = required(env, 'PEER_AAD_TENANT_ID');
  const audience = required(env, 'PEER_AAD_AUDIENCE');
  return {
    port: integer(env, 'PORT', 7340, 1),
    publicUrl: url(required(env, 'PEER_PUBLIC_URL'), 'PEER_PUBLIC_URL'),
    tenantId,
    audience,
    allowedRelayOids: [...new Set(allowedRelayOids)],
    allowedRelayOrigins: [...new Set(allowedRelayOrigins)],
    relayOriginsByOid,
    legacyRelayOids: [...new Set(legacyRelayOids)],
    ...(env.PEER_AAD_JWKS_URI
      ? { jwksUri: url(env.PEER_AAD_JWKS_URI, 'PEER_AAD_JWKS_URI') }
      : {}),
    tablesEndpoint: url(
      required(env, 'PEER_TABLES_ENDPOINT'),
      'PEER_TABLES_ENDPOINT',
    ),
    tablePrefix,
    relayAudience: required(env, 'PEER_RELAY_AUDIENCE'),
    sendOwnerOid: sendOwnerOid === 'true',
    ...(env.PEER_MANAGED_IDENTITY_CLIENT_ID
      ? { managedIdentityClientId: env.PEER_MANAGED_IDENTITY_CLIENT_ID }
      : {}),
    maxAttempts: integer(env, 'PEER_MAX_ATTEMPTS', 6, 1),
    baseRetryMs: integer(env, 'PEER_BASE_RETRY_MS', 1_000, 1),
    maxRetryMs: integer(env, 'PEER_MAX_RETRY_MS', 60_000, 1),
    messageTtlMs: integer(env, 'PEER_MESSAGE_TTL_MS', 86_400_000, 1),
    workerIntervalMs: integer(env, 'PEER_WORKER_INTERVAL_MS', 1_000, 50),
    workerBatchSize: integer(env, 'PEER_WORKER_BATCH_SIZE', 25, 1),
    deliveryLeaseMs: integer(env, 'PEER_DELIVERY_LEASE_MS', 30_000, 1_000),
    maxMessageChars: integer(env, 'PEER_MAX_MESSAGE_CHARS', 64_000, 1),
  };
}
