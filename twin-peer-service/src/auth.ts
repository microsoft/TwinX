// Copyright (c) Microsoft Corporation.
// Licensed under the MIT License.

import type { NextFunction, Request, Response } from 'express';
import { createRemoteJWKSet, decodeJwt, jwtVerify, type JWTPayload } from 'jose';
import type { RelayPrincipal } from './types.js';
import { errorFields, peerLog } from './log.js';

const PRINCIPAL = Symbol('relayPrincipal');

type AuthenticatedRequest = Request & {
  [PRINCIPAL]?: RelayPrincipal;
};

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

export interface BearerAuthOptions {
  tenantId: string;
  audience: string;
  allowedOids?: string[];
  jwksUri?: string;
  verify?: (token: string) => Promise<JWTPayload>;
  /** Enforce strict App-only claims (idtyp==='app' and non-empty azp/appid). Defaults true for cloud Entra JWTs. */
  strictAppClaims?: boolean;
}

function hasNonEmptyClaim(value: unknown): boolean {
  if (typeof value === 'string') return value.trim().length > 0;
  if (Array.isArray(value)) return value.length > 0;
  return value !== undefined && value !== null;
}

export class EntraBearerAuthenticator {
  private readonly verify: (token: string) => Promise<JWTPayload>;
  private readonly strictAppClaims: boolean;

  constructor(private readonly options: BearerAuthOptions) {
    this.strictAppClaims = options.strictAppClaims ?? (!options.verify && !options.jwksUri);
    if (options.verify) {
      this.verify = options.verify;
      return;
    }
    const jwks = createRemoteJWKSet(
      new URL(
        options.jwksUri ??
          `https://login.microsoftonline.com/${options.tenantId}/discovery/v2.0/keys`,
      ),
    );
    const issuers = [
      `https://login.microsoftonline.com/${options.tenantId}/v2.0`,
      `https://sts.windows.net/${options.tenantId}/`,
    ];
    this.verify = async (token) => {
      const { payload } = await jwtVerify(token, jwks, {
        issuer: issuers,
        audience: entraAudiences(options.audience),
        algorithms: ['RS256'],
      });
      return payload;
    };
  }

  readonly middleware = async (
    request: Request,
    response: Response,
    next: NextFunction,
  ): Promise<void> => {
    try {
      const authorization = request.header('authorization');
      if (!authorization?.startsWith('Bearer ')) {
        response.setHeader('WWW-Authenticate', 'Bearer');
        response.status(401).json({ error: 'bearer token required' });
        return;
      }
      const token = authorization.slice('Bearer '.length).trim();
      if (!token) {
        response.setHeader('WWW-Authenticate', 'Bearer');
        response.status(401).json({ error: 'bearer token required' });
        return;
      }
      const payload = await this.verify(token);
      const principal = this.principalFromPayload(payload);
      if (
        this.options.allowedOids &&
        !this.options.allowedOids.some((oid) => oid.toLowerCase() === principal.oid)
      ) {
        throw new Error('relay principal is not allowed');
      }
      const clientIp = String(request.headers['x-forwarded-for'] ?? '').split(',', 1)[0].trim()
        || request.ip
        || request.socket?.remoteAddress
        || '127.0.0.1';
      const userAgent = request.get('user-agent')?.trim() || undefined;
      const uriStem = (request.originalUrl || request.url || '/').split('?', 1)[0];
      const uti = typeof payload.uti === 'string' && payload.uti.trim().length > 0 ? payload.uti.trim() : undefined;
      const appId = (typeof payload.azp === 'string' && payload.azp) || (typeof payload.appid === 'string' && payload.appid) || undefined;
      response.locals.auditIdentity = {
        oid: principal.oid,
        ...(appId ? { appId } : {}),
        ...(uti ? { uti } : {}),
      };
      peerLog.info('peer-auth', 'authentication.accepted', {
        decision: 'allow',
        validator: 'jose',
        oid: principal.oid,
        ...(appId ? { appId } : {}),
        ...(uti ? { uti } : {}),
        clientIp,
        ...(userAgent ? { userAgent } : {}),
        uriStem,
      });
      (request as AuthenticatedRequest)[PRINCIPAL] = principal;
      next();
    } catch (error) {
      const clientIp = String(request.headers['x-forwarded-for'] ?? '').split(',', 1)[0].trim()
        || request.ip
        || request.socket?.remoteAddress
        || '127.0.0.1';
      const userAgent = request.get('user-agent')?.trim() || undefined;
      const uriStem = (request.originalUrl || request.url || '/').split('?', 1)[0];
      const token = request
        .header('authorization')
        ?.slice('Bearer '.length)
        .trim();
      let claims: Partial<
        Pick<JWTPayload, 'aud' | 'iss' | 'oid' | 'tid' | 'appid' | 'azp'>
      > = {};
      try {
        if (token) {
          const payload = decodeJwt(token);
          claims = {
            aud: payload.aud,
            iss: payload.iss,
            oid: payload.oid,
            tid: payload.tid,
            appid: payload.appid,
            azp: payload.azp,
          };
        }
      } catch {
        // A malformed token has no safe claims to include in diagnostics.
      }
      peerLog.warn('peer-auth', 'authentication.rejected', {
        decision: 'deny',
        validator: 'jose',
        claims,
        clientIp,
        ...(userAgent ? { userAgent } : {}),
        uriStem,
        ...errorFields(error),
      });
      response.setHeader('WWW-Authenticate', 'Bearer error="invalid_token"');
      response.status(401).json({ error: 'invalid bearer token' });
    }
  };

  private principalFromPayload(payload: JWTPayload): RelayPrincipal {
    if (hasNonEmptyClaim(payload.scp)) {
      throw new Error('delegated user token is not allowed');
    }
    if (this.strictAppClaims) {
      if (payload.idtyp !== 'app') {
        throw new Error('app token idtyp=app claim required');
      }
      if (!hasNonEmptyClaim(payload.azp) && !hasNonEmptyClaim(payload.appid)) {
        throw new Error('app token caller identity claim (azp or appid) required');
      }
    } else if (payload.idtyp !== undefined && payload.idtyp !== 'app') {
      throw new Error('non-app token is not allowed');
    }
    if (
      payload.aud !== undefined
      && !matchesEntraAudience(payload.aud, this.options.audience)
    ) {
      throw new Error('token audience mismatch');
    }
    if (
      typeof payload.oid !== 'string' ||
      !/^[0-9a-f]{8}-[0-9a-f]{4}-[0-9a-f]{4}-[0-9a-f]{4}-[0-9a-f]{12}$/i.test(
        payload.oid,
      ) ||
      payload.tid !== this.options.tenantId
    ) {
      throw new Error('token requires oid and matching tid claims');
    }
    return { oid: payload.oid.toLowerCase() };
  }
}

export function relayPrincipal(request: Request): RelayPrincipal {
  const principal = (request as AuthenticatedRequest)[PRINCIPAL];
  if (!principal) throw new Error('authenticated relay principal missing');
  return principal;
}
