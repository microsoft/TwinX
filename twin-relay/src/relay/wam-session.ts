// Copyright (c) Microsoft Corporation.
// Licensed under the MIT License.

import { createHash } from 'node:crypto';
import { SignJWT, jwtVerify } from 'jose';
import express, { type Express, type Request } from 'express';
import { rateLimit } from 'express-rate-limit';
import { AuthError, type TokenVerifier } from './auth.js';
import { log } from '../shared/log.js';

const SESSION_SECONDS = 15 * 60;
const LOGIN_SECONDS = 8 * 60 * 60;

export interface WamSessionOptions {
  enabled: boolean;
  tenantId: string;
  audience: string;
  issuer: string;
  signingSecret: string;
  verifyIdToken: TokenVerifier;
  /** Checks current ownership and availability. */
  authorizeBot: (botAppId: string, oid: string) => Promise<void>;
  fetchImpl?: typeof fetch;
}

export class WamSessions {
  private readonly key: Uint8Array;
  private discovery: Promise<string> | undefined;
  constructor(private readonly opts: WamSessionOptions) {
    this.key = createHash('sha256').update('twin-wam-session\0').update(opts.signingSecret).digest();
  }

  private enabled(): void {
    if (!this.opts.enabled) throw new AuthError('OIDC_DISABLED', 'WAM sessions are disabled');
  }

  private async userInfo(accessToken: string): Promise<string> {
    const fetchImpl = this.opts.fetchImpl ?? fetch;
    this.discovery ??= (async () => {
      const response = await fetchImpl(
        `https://login.microsoftonline.com/${this.opts.tenantId}/v2.0/.well-known/openid-configuration`,
        { redirect: 'error', signal: AbortSignal.timeout(10_000) },
      );
      if (!response.ok) throw new Error(`OIDC discovery HTTP ${response.status}`);
      const data: unknown = await response.json();
      if (!data || typeof data !== 'object' || !('userinfo_endpoint' in data)
        || data.userinfo_endpoint !== 'https://graph.microsoft.com/oidc/userinfo') {
        throw new Error('Unexpected Microsoft UserInfo endpoint');
      }
      return data.userinfo_endpoint;
    })().catch(error => { this.discovery = undefined; throw error; });
    const endpoint = await this.discovery;
    const response = await fetchImpl(endpoint, {
      headers: { authorization: `Bearer ${accessToken}` },
      redirect: 'error', signal: AbortSignal.timeout(10_000),
    });
    if (response.status === 401 || response.status === 403) {
      throw new AuthError('INVALID_TOKEN', 'Microsoft UserInfo rejected the access token');
    }
    if (!response.ok) throw new Error(`Microsoft UserInfo HTTP ${response.status}`);
    const info: unknown = await response.json();
    if (!info || typeof info !== 'object' || !('sub' in info)
      || typeof info.sub !== 'string' || !info.sub || info.sub.length > 512) {
      throw new AuthError('INVALID_TOKEN', 'Microsoft UserInfo returned no valid subject');
    }
    return info.sub;
  }

  private async policy(botAppId: string, oid: string): Promise<void> {
    await this.opts.authorizeBot(botAppId, oid);
  }

  private async sign(oid: string, sub: string, botAppId: string, loginExpiry: number) {
    const now = Math.floor(Date.now() / 1000);
    const usableUntil = Math.min(now + SESSION_SECONDS, loginExpiry);
    const token = await new SignJWT({
      tid: this.opts.tenantId, oid, botAppId, usableUntil,
    }).setProtectedHeader({ alg: 'HS256', typ: 'twin-wam-session' })
      .setIssuer(this.opts.issuer).setAudience(this.opts.audience)
      .setSubject(sub).setIssuedAt(now).setExpirationTime(loginExpiry).sign(this.key);
    return { token, expiresAt: usableUntil * 1000 };
  }

  async login(idToken: string, accessToken: string, botAppId: string) {
    this.enabled();
    const claims = await this.opts.verifyIdToken(idToken);
    if (claims.tid !== this.opts.tenantId || claims.aud !== this.opts.audience
      || claims.iss !== `https://login.microsoftonline.com/${this.opts.tenantId}/v2.0`
      || typeof claims.exp !== 'number' || claims.exp * 1000 <= Date.now()
      || typeof claims.oid !== 'string' || !claims.oid
      || typeof claims.sub !== 'string' || !claims.sub
      || claims.scp !== undefined || claims.idtyp === 'app') {
      throw new AuthError('INVALID_TOKEN', 'Invalid WAM login identity');
    }
    await this.policy(botAppId, claims.oid);
    if (await this.userInfo(accessToken) !== claims.sub) {
      throw new AuthError('INVALID_TOKEN', 'UserInfo and login identity do not match');
    }
    await this.policy(botAppId, claims.oid);
    return this.sign(claims.oid, claims.sub, botAppId, Math.floor(Date.now() / 1000) + LOGIN_SECONDS);
  }

  private async readAny(token: string) {
    this.enabled();
    const { payload, protectedHeader } = await jwtVerify(token, this.key, {
      issuer: this.opts.issuer, audience: this.opts.audience, algorithms: ['HS256'],
    });
    if (protectedHeader.typ !== 'twin-wam-session' || payload.tid !== this.opts.tenantId
      || typeof payload.botAppId !== 'string' || !payload.botAppId
      || typeof payload.oid !== 'string' || !payload.oid
      || typeof payload.sub !== 'string' || !payload.sub
      || typeof payload.exp !== 'number' || typeof payload.usableUntil !== 'number') {
      throw new AuthError('INVALID_TOKEN', 'Invalid WAM session');
    }
    return { oid: payload.oid, sub: payload.sub, botAppId: payload.botAppId, exp: payload.exp, usableUntil: payload.usableUntil };
  }

  private async read(token: string, botAppId: string) {
    const session = await this.readAny(token);
    if (session.botAppId !== botAppId) {
      throw new AuthError('INVALID_TOKEN', 'Invalid WAM session');
    }
    return session;
  }

  async renew(token: string, accessToken: string, botAppId: string) {
    const session = await this.read(token, botAppId);
    await this.policy(botAppId, session.oid);
    if (await this.userInfo(accessToken) !== session.sub) {
      throw new AuthError('INVALID_TOKEN', 'UserInfo identity changed');
    }
    await this.policy(botAppId, session.oid);
    // Renewal never extends the original eight-hour login boundary.
    return this.sign(session.oid, session.sub, botAppId, session.exp);
  }

  async authorize(token: string, botAppId: string) {
    const session = await this.read(token, botAppId);
    if (session.usableUntil * 1000 <= Date.now()) {
      throw new AuthError('INVALID_TOKEN', 'WAM connection session expired');
    }
    await this.policy(botAppId, session.oid);
    return { oid: session.oid, upn: 'unknown', expiresAt: session.usableUntil * 1000 };
  }

  /** Authorize a WAM session bearer token for narrow bot-scoped HTTP calls. */
  async authorizeBearer(token: string, expectedBotAppId?: string) {
    const session = await this.readAny(token);
    if (expectedBotAppId !== undefined && session.botAppId !== expectedBotAppId) {
      throw new AuthError('INVALID_TOKEN', 'WAM session does not match target bot');
    }
    if (session.usableUntil * 1000 <= Date.now()) {
      throw new AuthError('INVALID_TOKEN', 'WAM connection session expired');
    }
    await this.policy(session.botAppId, session.oid);
    return { oid: session.oid, botAppId: session.botAppId, expiresAt: session.usableUntil * 1000 };
  }

  mount(app: Express): void {
    const field = (req: Request, name: string): string => {
      const value: unknown = req.body?.[name];
      if (typeof value !== 'string' || !value || value.length > (name === 'botAppId' ? 128 : 32_768)) {
        throw new AuthError('INVALID_TOKEN', `Invalid ${name}`);
      }
      return value;
    };
    const wamAuthRateLimit = rateLimit({
      windowMs: 60_000,
      limit: 120,
      standardHeaders: true,
      legacyHeaders: false,
      validate: false,
      keyGenerator: (req) => (typeof req.body?.botAppId === 'string' && req.body.botAppId) || req.ip || 'unknown',
    });
    for (const action of ['login', 'renew'] as const) {
      app.post(`/api/auth/wam/${action}`, express.json({ limit: '80kb' }), wamAuthRateLimit, async (req, res) => {
        res.set('Cache-Control', 'no-store');
        try {
          const botAppId = field(req, 'botAppId');
          const token = field(req, action === 'login' ? 'idToken' : 'sessionToken');
          const accessToken = field(req, 'accessToken');
          const result = action === 'login'
            ? await this.login(token, accessToken, botAppId)
            : await this.renew(token, accessToken, botAppId);
          log.info('[wam-session]', { action, botAppId, outcome: 'accepted' });
          res.json(result);
        } catch (error) {
          const code = error instanceof AuthError ? error.code
            : error && typeof error === 'object' && 'code' in error && String(error.code).startsWith('ERR_J')
              ? 'INVALID_TOKEN' : 'AUTH_UNAVAILABLE';
          log.warn('[wam-session]', {
            action, outcome: 'rejected', code,
            errorName: error instanceof Error ? error.name : typeof error,
          });
          res.status(code === 'AUTH_UNAVAILABLE' ? 503 : 401).json({ error: code });
        }
      });
    }
  }
}
