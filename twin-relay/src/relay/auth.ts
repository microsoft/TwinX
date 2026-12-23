// Copyright (c) Microsoft Corporation.
// Licensed under the MIT License.

// AAD token authorization for the legacy socket namespace (multi-bot variant).
//
// Differs from twin-relay/auth.ts in TWO ways:
//   1. No OWNER_AAD_ID lock — any user in the tenant who has the twin.connect
//      scope can connect. Per-bot isolation is enforced at the conversation
//      layer (conversations are owned by oid).
//   2. Returns the full set of authorized claims (oid + upn) for downstream
//      partitioning of state by ownerOid.

import { createRemoteJWKSet, jwtVerify, type JWTPayload } from 'jose';

export function entraAudiences(audience: string): string[] {
  const bare = audience.trim().replace(/^api:\/\//i, '');
  return bare ? [bare, `api://${bare}`] : [];
}

export function matchesEntraAudience(
  claimAud: string | string[] | undefined,
  audience: string,
): boolean {
  const accepted = new Set(entraAudiences(audience).map((a) => a.toLowerCase()));
  if (accepted.size === 0) return false;
  const values = Array.isArray(claimAud)
    ? claimAud
    : typeof claimAud === 'string'
      ? [claimAud]
      : [];
  return values.some((v) => accepted.has(v.toLowerCase()));
}

export type TokenVerifier = (token: string) => Promise<JWTPayload>;

export interface AuthorizeOptions {
  tenantId: string;
  audience: string;
  requiredScope: string;
}

export interface AuthorizedClaims {
  oid: string;
  upn: string;
  uti?: string;
  appId?: string;
}

export type AuthErrorCode =
  | 'NO_TOKEN'
  | 'INVALID_TOKEN'
  | 'WRONG_TENANT'
  | 'MISSING_OID'
  | 'MISSING_SCOPE'
  | 'OIDC_DISABLED'
  | 'OIDC_POLICY_REJECTED';

export class AuthError extends Error {
  constructor(public code: AuthErrorCode, message: string) {
    super(message);
  }
}

export async function authorize(
  token: unknown,
  verify: TokenVerifier,
  opts: AuthorizeOptions,
  tokenType: 'access' | 'oidc' = 'access',
): Promise<AuthorizedClaims> {
  if (typeof token !== 'string' || token.length === 0) {
    throw new AuthError('NO_TOKEN', 'missing handshake.auth.token');
  }

  let payload: JWTPayload;
  try {
    payload = await verify(token);
  } catch (err) {
    const msg = err instanceof Error ? err.message : 'verification failed';
    throw new AuthError('INVALID_TOKEN', msg);
  }

  if (payload.tid !== opts.tenantId) {
    throw new AuthError('WRONG_TENANT', `tid=${String(payload.tid)} != ${opts.tenantId}`);
  }

  if (typeof payload.oid !== 'string' || payload.oid.length === 0) {
    throw new AuthError('MISSING_OID', 'token missing oid claim');
  }

  if (tokenType === 'oidc' && (
    payload.aud !== opts.audience
    || payload.iss !== `https://login.microsoftonline.com/${opts.tenantId}/v2.0`
    || typeof payload.exp !== 'number' || payload.exp * 1000 <= Date.now()
    || typeof payload.sub !== 'string' || payload.sub.length === 0
    || payload.scp !== undefined || payload.idtyp === 'app'
  )) {
    throw new AuthError('INVALID_TOKEN', 'invalid OIDC identity token');
  }
  if (tokenType === 'access') {
    if (payload.idtyp === 'app') {
      throw new AuthError('INVALID_TOKEN', 'app token is not allowed for user route');
    }
    if (
      payload.aud !== undefined
      && !matchesEntraAudience(payload.aud, opts.audience)
    ) {
      throw new AuthError('INVALID_TOKEN', 'token audience mismatch');
    }
    if (!hasScope(payload, opts.requiredScope)) {
      throw new AuthError('MISSING_SCOPE', `scp lacks ${opts.requiredScope}`);
    }
  }

  const upn =
    typeof payload.preferred_username === 'string'
      ? payload.preferred_username
      : typeof payload.upn === 'string'
        ? payload.upn
        : 'unknown';

  const uti = typeof payload.uti === 'string' && payload.uti.length > 0 ? payload.uti : undefined;
  const appId = typeof payload.azp === 'string' && payload.azp.length > 0
    ? payload.azp
    : typeof payload.appid === 'string' && payload.appid.length > 0
      ? payload.appid
      : undefined;

  return {
    oid: payload.oid,
    upn,
    ...(uti ? { uti } : {}),
    ...(appId ? { appId } : {}),
  };
}

export function buildAadTokenVerifier(
  tenantId: string,
  audience: string,
): TokenVerifier {
  const expectedIssuer = `https://login.microsoftonline.com/${tenantId}/v2.0`;
  const jwks = createRemoteJWKSet(
    new URL(`https://login.microsoftonline.com/${tenantId}/discovery/v2.0/keys`),
  );
  return async (token) => {
    const { payload } = await jwtVerify(token, jwks, {
      issuer: expectedIssuer,
      audience,
    });
    return payload;
  };
}

const SCOPE_DELIM = /\s+/;

function hasScope(payload: JWTPayload, required: string): boolean {
  const raw = (payload as { scp?: unknown }).scp;
  if (typeof raw !== 'string') return false;
  return raw.split(SCOPE_DELIM).includes(required);
}
