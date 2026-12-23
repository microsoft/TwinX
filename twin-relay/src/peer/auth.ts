// Copyright (c) Microsoft Corporation.
// Licensed under the MIT License.

import type { NextFunction, Request, Response } from 'express';
import { createRemoteJWKSet, jwtVerify, type JWTPayload } from 'jose';
import { entraAudiences, matchesEntraAudience } from '../relay/auth.js';
import { log } from '../shared/log.js';
import { safeErrorClass, sanitizeErrorMessage } from '../shared/safe-error.js';

const PEER_PRINCIPAL = Symbol('peerPrincipal');

type AuthenticatedPeerRequest = Request & {
  [PEER_PRINCIPAL]?: { oid: string };
};

export interface PeerBearerAuthOptions {
  tenantId: string;
  audience: string;
  callerOid?: string;
  isAllowedCaller?: (oid: string) => Promise<boolean>;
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

export class PeerBearerAuthenticator {
  private readonly verify: (token: string) => Promise<JWTPayload>;
  private readonly strictAppClaims: boolean;

  constructor(private readonly options: PeerBearerAuthOptions) {
    this.strictAppClaims = options.strictAppClaims ?? (!options.verify && !options.jwksUri);
    if (options.verify) {
      this.verify = options.verify;
      return;
    }
    const jwks = createRemoteJWKSet(new URL(
      options.jwksUri
        ?? `https://login.microsoftonline.com/${options.tenantId}/discovery/v2.0/keys`,
    ));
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
      if (!authorization?.startsWith('Bearer ')) throw new Error('bearer token required');
      const token = authorization.slice('Bearer '.length).trim();
      if (!token) throw new Error('bearer token required');
      const payload = await this.verify(token);
      if (hasNonEmptyClaim(payload.scp)) {
        throw new Error('delegated user token not allowed');
      }
      if (this.strictAppClaims) {
        if (payload.idtyp !== 'app') {
          throw new Error('app token idtyp=app claim required');
        }
        if (!hasNonEmptyClaim(payload.azp) && !hasNonEmptyClaim(payload.appid)) {
          throw new Error('app token caller identity claim (azp or appid) required');
        }
      } else if (payload.idtyp !== undefined && payload.idtyp !== 'app') {
        throw new Error('non-app token not allowed');
      }
      if (
        payload.aud !== undefined
        && !matchesEntraAudience(payload.aud, this.options.audience)
      ) {
        throw new Error('peer audience mismatch');
      }
      const oid = typeof payload.oid === 'string' ? payload.oid.toLowerCase() : '';
      const allowed = oid !== '' && (
        this.options.isAllowedCaller
          ? await this.options.isAllowedCaller(oid)
          : oid === this.options.callerOid?.toLowerCase()
      );
      if (
        payload.tid !== this.options.tenantId
        || !allowed
      ) {
        throw new Error('peer principal mismatch');
      }
      const uti = typeof payload.uti === 'string' && payload.uti.length > 0 ? payload.uti : undefined;
      const appId = typeof payload.azp === 'string' && payload.azp.length > 0
        ? payload.azp
        : typeof payload.appid === 'string' && payload.appid.length > 0
          ? payload.appid
          : undefined;
      const clientIp = String(request.headers['x-forwarded-for'] ?? '').split(',', 1)[0].trim()
        || request.ip
        || request.socket?.remoteAddress
        || '127.0.0.1';
      const userAgent = typeof request.headers['user-agent'] === 'string'
        ? request.headers['user-agent'].slice(0, 200)
        : undefined;
      const uriStem = (request.originalUrl || request.url || '/').split('?', 1)[0];
      log.info('[peer-auth]', {
        validator: 'jose',
        outcome: 'accepted',
        oid,
        ...(uti ? { uti } : {}),
        ...(appId ? { appId } : {}),
        clientIp,
        ...(userAgent ? { userAgent } : {}),
        uriStem,
      });
      (request as AuthenticatedPeerRequest)[PEER_PRINCIPAL] = {
        oid,
      };
      next();
    } catch (err) {
      const clientIp = String(request.headers['x-forwarded-for'] ?? '').split(',', 1)[0].trim()
        || request.ip
        || request.socket?.remoteAddress
        || '127.0.0.1';
      const userAgent = typeof request.headers['user-agent'] === 'string'
        ? request.headers['user-agent'].slice(0, 200)
        : undefined;
      const uriStem = (request.originalUrl || request.url || '/').split('?', 1)[0];
      log.warn('[peer-auth]', {
        validator: 'jose',
        outcome: 'rejected',
        clientIp,
        ...(userAgent ? { userAgent } : {}),
        uriStem,
        errorClass: safeErrorClass(err),
        error: sanitizeErrorMessage(err),
      });
      response.setHeader('WWW-Authenticate', 'Bearer error="invalid_token"');
      response.status(401).json({ error: 'invalid bearer token' });
    }
  };
}

export function peerPrincipal(request: Request): { oid: string } {
  const principal = (request as AuthenticatedPeerRequest)[PEER_PRINCIPAL];
  if (!principal) throw new Error('authenticated peer principal missing');
  return principal;
}
