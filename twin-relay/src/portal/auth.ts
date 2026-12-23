// Copyright (c) Microsoft Corporation.
// Licensed under the MIT License.

// AAD OIDC sign-in for the management portal.
//
// Auth-code with PKCE against the shared app reg (same one used by /twin WS).
// The app reg's redirect URI is registered under the "Web" platform, which
// AAD treats as a confidential client — so the token exchange requires a
// client credential. We do NOT use a client_secret (none is configured on the
// app reg). Instead we use Workload Identity Federation:
//   - The App Service has a User-Assigned Managed Identity (UAMI).
//   - The UAMI mints a JWT for audience `api://AzureADTokenExchange`.
//   - The app reg has a federated credential trusting that UAMI's iss/sub/aud.
//   - We send the UAMI's JWT as `client_assertion` in the token exchange.
//
// Locally (no UAMI), set the app reg redirect URI under the "SPA" or
// "publicClient" platform and unset TWIN_UAMI_CLIENT_ID; we fall back to
// PKCE-only token exchange.
//
// Session cookie: HMAC-signed JSON bound to a durable, revocable user generation.
// The portal validates AAD-issued ID tokens with the same jose JWKS used by
// the relay's WS auth.

import { randomBytes, createHmac, createHash, timingSafeEqual } from 'node:crypto';
import type { Request, Response, NextFunction } from 'express';
import { urlencoded } from 'express';
import { rateLimit } from 'express-rate-limit';
import { createRemoteJWKSet, decodeProtectedHeader, jwtVerify, type JWTPayload } from 'jose';
import { ManagedIdentityCredential } from '@azure/identity';

import type { AppConfig } from '../config.js';
import { matchesCreatorEntry } from '../registry/settings.js';
import { log } from '../shared/log.js';
import { safeErrorClass, safeIdpErrorCode, sanitizeErrorMessage } from '../shared/safe-error.js';
import { buildAadTokenVerifier, matchesEntraAudience } from '../relay/auth.js';
import { openPortalSessionStore, type PortalSessionStore } from './session-store.js';
import { signOutPage } from './signout-page.js';
import { applyRelayCsp, RELAY_DEFAULT_CSP } from '../http.js';

const SESSION_COOKIE = 'twin_portal_session';
const STATE_COOKIE = 'twin_portal_state';
const SESSION_TTL_MS = 8 * 60 * 60 * 1000; // 8h
const SESSION_RECHECK_MS = 5_000;

export interface PortalSession {
  oid: string;
  upn: string;
  name: string;
  exp: number;
  authMode?: 'browser';
  /** Absent for provider-owned bearer tokens, which Portal logout cannot revoke. */
  generation?: string;
  /** Unique for newly-issued cookies; old generation-bound cookies remain valid. */
  sessionId?: string;
  /** Request-only CSRF proof derived from the exact verified cookie, never signed into it. */
  csrfToken?: string;
  /** Request-only AAD token unique identifier (uti) for security audit correlation. */
  uti?: string;
  /** Request-only calling application ID (azp/appid) for security audit correlation. */
  appId?: string;
}

export interface AuthMiddleware {
  /** Express middleware: require a valid session, else redirect to login. */
  requireSession: (req: Request, res: Response, next: NextFunction) => void;
  /** Optional read of the current session (returns null when unauthenticated). */
  getSession: (req: Request) => Promise<PortalSession | null>;
  /** Mount /portal/auth/{login,callback,logout} on the given subrouter. */
  mountAuthRoutes: (router: import('express').Router) => void;
  /** Require same-origin metadata and a session-bound token for cookie mutations. */
  requireCsrf: (req: Request, res: Response, next: NextFunction) => void;
}

export interface AuthHooks {
  sessionStore?: PortalSessionStore;
  /** Fired after a successful AAD callback validation. Used to track sign-ins. */
  onSignIn?: (session: PortalSession) => void;
  /** Optional verifier for Relay-issued WAM session bearer tokens on narrow bot routes. */
  verifyWamSession?: (token: string, req: Request) => Promise<PortalSession | null>;
}

interface OidcState {
  state: string;
  codeVerifier: string;
  target: string;
  exp: number;
}

export function buildAuth(cfg: AppConfig, hooks: AuthHooks = {}): AuthMiddleware {
  let sessionStore = hooks.sessionStore;
  const sessions = () => sessionStore ??= openPortalSessionStore(cfg);
  const jwks = createRemoteJWKSet(
    new URL(`https://login.microsoftonline.com/${cfg.tenantId}/discovery/v2.0/keys`),
  );
  const redirectUri = `${cfg.publicBaseUrl}/portal/auth/callback`;
  const verifyAccessToken = buildAadTokenVerifier(cfg.tenantId, cfg.appRegClientId);

  // Optional UAMI credential for federated client_assertion. When the app reg
  // is configured as a confidential client (Web platform redirect URI) we MUST
  // present a credential; AAD federation lets us prove identity using a token
  // minted by the assigned UAMI instead of a client secret.
  const uamiCredential = cfg.uamiClientId.length > 0
    ? new ManagedIdentityCredential({ clientId: cfg.uamiClientId })
    : null;

  // Microsoft-documented audience for federated identity credentials.
  // The UAMI gets a JWT for this scope; AAD validates it against the
  // federated credential configured on the target app reg.
  const FEDERATION_SCOPE = 'api://AzureADTokenExchange/.default';

  async function getFederatedClientAssertion(): Promise<string | null> {
    if (!uamiCredential) return null;
    const token = await uamiCredential.getToken(FEDERATION_SCOPE);
    if (!token || !token.token) return null;
    return token.token;
  }

  const signPayload = (payload: unknown, purpose = 'session'): string => {
    const body = Buffer.from(JSON.stringify(payload), 'utf8').toString('base64url');
    const signedBody = purpose === 'session' ? body : `${purpose}:${body}`;
    const mac = createHmac('sha256', cfg.cookieSecret).update(signedBody).digest('base64url');
    return `${body}.${mac}`;
  };

  const verifyPayload = <T>(raw: string | undefined, purpose = 'session'): T | null => {
    if (!raw) return null;
    if (raw.split('.').length !== 2) return null;
    const [body, mac] = raw.split('.');
    if (!body || !mac) return null;
    const signedBody = purpose === 'session' ? body : `${purpose}:${body}`;
    const expected = createHmac('sha256', cfg.cookieSecret).update(signedBody).digest('base64url');
    const actualBytes = Buffer.from(mac);
    const expectedBytes = Buffer.from(expected);
    if (actualBytes.length !== expectedBytes.length || !timingSafeEqual(actualBytes, expectedBytes)) return null;
    try {
      return JSON.parse(Buffer.from(body, 'base64url').toString('utf8')) as T;
    } catch {
      return null;
    }
  };

  const verifySession = (raw: string | undefined): PortalSession | null => {
    const decoded = verifyPayload<PortalSession>(raw, 'portal-session-v2');
    if (typeof decoded?.oid !== 'string' || !decoded.oid || typeof decoded.generation !== 'string'
      || !/^[0-9a-f]{32}$/.test(decoded.generation)
      || !Number.isSafeInteger(decoded.exp) || decoded.exp <= Date.now()) return null;
    return decoded;
  };

  const parseCookies = (header: string | undefined): Record<string, string> => {
    if (!header) return {};
    const out: Record<string, string> = {};
    for (const part of header.split(';')) {
      const idx = part.indexOf('=');
      if (idx < 0) continue;
      const k = part.slice(0, idx).trim();
      const v = part.slice(idx + 1).trim();
      if (k) {
        try { out[k] = decodeURIComponent(v); } catch { /* Malformed cookies are not credentials. */ }
      }
    }
    return out;
  };

  const getSession: AuthMiddleware['getSession'] = async (req) => {
    const cookies = parseCookies(req.headers.cookie);
    const raw = cookies[SESSION_COOKIE];
    const session = verifySession(raw);
    if (session && await sessions().isCurrent(session.oid, session.generation!) && session.exp > Date.now()) {
      return withCsrf(session, raw);
    }
    return null;
  };
  const withCsrf = (session: PortalSession, raw: string): PortalSession => ({
    ...session, csrfToken: createHmac('sha256', cfg.cookieSecret)
      .update('portal-csrf-v1:').update(raw).digest('base64url'),
  });
  const logoutSession = async (req: Request, res: Response): Promise<PortalSession | null> => {
    const current = await getSession(req);
    if (current) return current;
    // An old proof permits local cleanup after a lost revocation acknowledgement,
    // never another revocation or business operation.
    res.locals.logoutCleanupOnly = true;
    const cookies = parseCookies(req.headers.cookie);
    const raw = cookies[SESSION_COOKIE];
    const old = verifySession(raw);
    return old ? withCsrf(old, raw) : null;
  };

  const sessionUnavailable = (res: Response, error: unknown): void => {
    // Storage errors can contain URLs/identifiers. Never log the raw exception.
    log.warn('[portal-auth] session storage unavailable', { errorClass: safeErrorClass(error) });
    res.setHeader('Cache-Control', 'no-store');
    if (res.locals.relayCspKind === 'default' || res.getHeader('Content-Security-Policy') === RELAY_DEFAULT_CSP) {
      applyRelayCsp(res, 'portal');
    }
    res.status(503).type('html').send(signOutPage('unavailable'));
  };

  // Headless / scripted auth: accept an AAD ACCESS token via
  // `Authorization: Bearer <token>` as an alternative to the browser session
  // cookie. Validated with the SAME semantics as the /twin WS gate — issuer +
  // audience (appRegClientId) + tenant + `scp` must include the twin scope
  // (default `twin.connect`) — so the exact token twin-main already mints from
  // `az account get-access-token --resource api://<appRegClientId>` works here
  // too. Identity-only: the creator allowlist (canCreate) still gates bot
  // creation and ARM work runs under the relay's own managed identity, so a
  // bearer caller can do nothing a cookie caller couldn't. Returns a
  // PortalSession on success, else null.
  const verifyBearerSession = async (req: Request): Promise<PortalSession | null> => {
    const authz = req.headers.authorization;
    if (typeof authz !== 'string' || !/^Bearer\s+/i.test(authz)) return null;
    const token = authz.replace(/^Bearer\s+/i, '').trim();
    if (!token) return null;
    let isWamToken = false;
    try {
      isWamToken = decodeProtectedHeader(token).typ === 'twin-wam-session';
    } catch {
      return null;
    }
    if (isWamToken) {
      if (!hooks.verifyWamSession) return null;
      try {
        return await hooks.verifyWamSession(token, req);
      } catch {
        return null;
      }
    }
    let payload: JWTPayload;
    try {
      payload = await verifyAccessToken(token);
    } catch {
      return null;
    }
    if (payload.tid !== cfg.tenantId) return null;
    if (payload.idtyp === 'app') return null;
    if (
      payload.aud !== undefined
      && !matchesEntraAudience(payload.aud, cfg.appRegClientId)
    ) {
      return null;
    }
    const oid = typeof payload.oid === 'string' && payload.oid.length > 0 ? payload.oid : null;
    if (!oid) return null;
    const scpRaw = (payload as { scp?: unknown }).scp;
    const scp = typeof scpRaw === 'string' ? scpRaw : '';
    if (!scp.split(/\s+/).includes(cfg.twinScope)) return null;
    const upn =
      typeof payload.preferred_username === 'string'
        ? payload.preferred_username
        : typeof payload.upn === 'string'
          ? payload.upn
          : 'unknown';
    const name = typeof payload.name === 'string' && payload.name.length > 0 ? payload.name : upn;
    const uti = typeof payload.uti === 'string' && payload.uti.length > 0 ? payload.uti : undefined;
    const appId = typeof payload.azp === 'string' && payload.azp.length > 0
      ? payload.azp
      : typeof payload.appid === 'string' && payload.appid.length > 0
        ? payload.appid
        : undefined;
    const tokenExpMs = typeof payload.exp === 'number' && Number.isFinite(payload.exp) ? payload.exp * 1000 : Infinity;
    return {
      oid,
      upn,
      name,
      exp: Math.min(Date.now() + SESSION_TTL_MS, tokenExpMs),
      ...(uti ? { uti } : {}),
      ...(appId ? { appId } : {}),
    };
  };

  const reqAudit = (req: Request): { clientIp: string; userAgent?: string; uriStem: string } => {
    const clientIp = String(req.headers['x-forwarded-for'] ?? '').split(',', 1)[0].trim()
      || req.ip
      || req.socket?.remoteAddress
      || '127.0.0.1';
    const userAgent = typeof req.headers['user-agent'] === 'string'
      ? req.headers['user-agent'].slice(0, 200)
      : undefined;
    const uriStem = (req.originalUrl || req.url || '/').split('?', 1)[0];
    return { clientIp, ...(userAgent ? { userAgent } : {}), uriStem };
  };

  const startOidc = (res: Response, target: string): void => {
    const state = randomBytes(16).toString('base64url');
    const codeVerifier = randomBytes(32).toString('base64url');
    const codeChallenge = sha256base64url(codeVerifier);
    const stash: OidcState = {
      state,
      codeVerifier,
      target,
      exp: Date.now() + 10 * 60_000,
    };
    const stateBody = Buffer.from(JSON.stringify(stash), 'utf8').toString('base64url');
    const stateMac = createHmac('sha256', cfg.cookieSecret).update(stateBody).digest('base64url');
    res.setHeader('Set-Cookie', cookieAttrs(STATE_COOKIE, `${stateBody}.${stateMac}`, 10 * 60));

    const url =
      `https://login.microsoftonline.com/${cfg.tenantId}/oauth2/v2.0/authorize?` +
      new URLSearchParams({
        client_id: cfg.appRegClientId,
        response_type: 'code',
        redirect_uri: redirectUri,
        response_mode: 'query',
        scope: 'openid profile email',
        state,
        code_challenge: codeChallenge,
        code_challenge_method: 'S256',
      }).toString();
    res.redirect(url);
  };

  const requireSession: AuthMiddleware['requireSession'] = async (req, res, next) => {
    res.setHeader('Cache-Control', 'private, no-store');
    let sess: PortalSession | null;
    try { sess = await getSession(req); }
    catch (error) { sessionUnavailable(res, error); return; }
    if (sess) {
      (req as Request & { session?: PortalSession }).session = sess;
      res.locals.portalCsrfToken = sess.csrfToken;
      // A request-time check alone leaves existing SSE/tunnel responses alive
      // after remote logout. Revalidate long responses; an unavailable store
      // must not keep them authorized indefinitely.
      let timer: ReturnType<typeof setTimeout>;
      let deadline: ReturnType<typeof setTimeout> | undefined;
      const recheck = async (): Promise<void> => {
        if (res.destroyed || res.writableEnded) return;
        deadline = setTimeout(() => res.destroy(), SESSION_RECHECK_MS).unref();
        try {
          if (sess.exp <= Date.now() || !await sessions().isCurrent(sess.oid, sess.generation!)) res.destroy();
        } catch (error) {
          log.warn('[portal-auth] active session check unavailable', { errorClass: safeErrorClass(error) });
          res.destroy();
        } finally {
          clearTimeout(deadline);
        }
        if (!res.destroyed && !res.writableEnded) timer = setTimeout(recheck, SESSION_RECHECK_MS).unref();
      };
      timer = setTimeout(recheck, Math.min(SESSION_RECHECK_MS, sess.exp - Date.now())).unref();
      res.once('close', () => { clearTimeout(timer); clearTimeout(deadline); });
      next();
      return;
    }
    // Bearer-token path (headless / scripted). Never triggers the AAD redirect —
    // an explicit `Authorization: Bearer` either validates or 401s as JSON.
    if (typeof req.headers.authorization === 'string' && /^Bearer\s+/i.test(req.headers.authorization)) {
      const audit = reqAudit(req);
      verifyBearerSession(req)
        .then((bs) => {
          if (bs) {
            (req as Request & { session?: PortalSession }).session = bs;
            log.info('[portal-auth] bearer session', {
              outcome: 'authorized',
              oid: bs.oid,
              ...(bs.uti ? { uti: bs.uti } : {}),
              ...(bs.appId ? { appId: bs.appId } : {}),
              ...audit,
            });
            next();
            return;
          }
          log.warn('[portal-auth] bearer verify rejected', {
            outcome: 'rejected',
            ...audit,
          });
          res.status(401).json({ error: 'invalid or unauthorized bearer token' });
        })
        .catch((err) => {
          log.warn('[portal-auth] bearer verify rejected', {
            outcome: 'rejected',
            ...audit,
            errorClass: safeErrorClass(err),
            error: sanitizeErrorMessage(err),
          });
          res.status(401).json({
            error: 'bearer verification failed',
          });
        });
      return;
    }
    // No session. Only START the auth-code flow for a top-level document
    // navigation. Sub-resource/XHR requests get a bare 401 instead and
    // never touch the state cookie.
    if (!isTopLevelNavigation(req)) {
      res.status(401).send('not authenticated');
      return;
    }
    startOidc(res, req.originalUrl ?? '/portal');
  };

  const authEndpointRateLimit = rateLimit({
    windowMs: 60_000,
    limit: 120,
    standardHeaders: true,
    legacyHeaders: false,
    validate: false,
    keyGenerator: (req) => (req as Request & { session?: PortalSession }).session?.oid ?? req.ip ?? 'unknown',
  });

  const mountAuthRoutes: AuthMiddleware['mountAuthRoutes'] = (router) => {
    router.get('/auth/csrf', authEndpointRateLimit, requireSession, (req, res) => {
      const session = (req as Request & { session?: PortalSession }).session;
      res.set({ 'Cache-Control': 'private, no-store', 'X-Content-Type-Options': 'nosniff' });
      if (!session?.csrfToken) {
        res.status(400).json({ error: 'cookie session required' });
        return;
      }
      res.json({ token: session.csrfToken });
    });

    router.get('/auth/login', (req, res) => {
      // Same as requireSession but force a fresh login; redirect to /portal.
      res.redirect(req.query.forceRouting === 'true' ? '/portal?forceRouting=true' : '/portal');
    });

    router.use('/auth/logout', (_req, res, next) => {
      res.setHeader('Cache-Control', 'no-store');
      applyRelayCsp(res, 'portal');
      next();
    });
    router.get('/auth/logout', authEndpointRateLimit, async (req, res) => {
      try { res.type('html').send(signOutPage('confirm', (await logoutSession(req, res))?.csrfToken)); }
      catch (error) { sessionUnavailable(res, error); }
    });

    router.post('/auth/logout', authEndpointRateLimit, async (req, res, next) => {
      try {
        const session = await logoutSession(req, res);
        if (!session) { res.status(401).json({ error: 'not authenticated' }); return; }
        (req as Request & { session?: PortalSession }).session = session;
        next();
      } catch (error) { sessionUnavailable(res, error); }
    }, requireCsrf, async (req, res) => {
      res.setHeader('Cache-Control', 'no-store');
      res.setHeader('Referrer-Policy', 'no-referrer');
      if (!isSameOriginUnsafeRequest(String(req.headers.origin ?? ''), String(req.headers['sec-fetch-site'] ?? ''), cfg.publicBaseUrl)) {
        res.status(403).json({ error: 'cross-site request blocked' });
        return;
      }
      const cookies = parseCookies(req.headers.cookie);
      try {
        if (!res.locals.logoutCleanupOnly) {
          const session = verifySession(cookies[SESSION_COOKIE]);
          if (session) await sessions().revoke(session.oid, session.generation!);
        }
      } catch (error) {
        // Keep cookies so a failed/uncertain write can be retried. Never report
        // remote sign-out success before durable revocation is acknowledged.
        sessionUnavailable(res, error);
        return;
      }
      res.setHeader('Set-Cookie', [
        cookieAttrs(SESSION_COOKIE, '', 0),
        cookieAttrs(STATE_COOKIE, '', 0),
      ]);
      // Do not use "cookies": its domain-wide scope can sign out unrelated
      // sibling applications. Delete only our cookies with their exact paths.
      res.setHeader('Clear-Site-Data', '"cache", "storage"');
      res.type('html').send(signOutPage('complete'));
    });

    router.get('/auth/callback', async (req, res) => {
      res.setHeader('Cache-Control', 'no-store');
      applyRelayCsp(res, 'default');
      const { code, state, error } = req.query;
      if (typeof state !== 'string' || (!code && !error)) {
        res.status(400).send('missing code or state');
        return;
      }
      const cookies = parseCookies(req.headers.cookie);
      const rawState = cookies[STATE_COOKIE];
      if (!rawState) {
        res.status(400).send('no state cookie');
        return;
      }
      const [body, mac] = rawState.split('.');
      const expected = createHmac('sha256', cfg.cookieSecret).update(body ?? '').digest('base64url');
      if (mac !== expected) {
        res.status(400).send('state mac mismatch');
        return;
      }
      let stash: OidcState;
      try {
        stash = JSON.parse(Buffer.from(body, 'base64url').toString('utf8'));
      } catch {
        res.status(400).send('state decode failed');
        return;
      }
      if (stash.state !== state) {
        res.status(400).send('state mismatch');
        return;
      }
      if (stash.exp < Date.now()) {
        res.status(400).send('state expired');
        return;
      }
      const failCallback = (status: number, message: string): void => {
        res.setHeader('Set-Cookie', cookieAttrs(STATE_COOKIE, '', 0));
        res.status(status).send(message);
      };
      if (error !== undefined || typeof code !== 'string' || !code) {
        const idpCode = safeIdpErrorCode(error);
        log.warn('[portal-auth] identity provider rejected sign-in', {
          outcome: 'rejected', ...(idpCode ? { idpCode } : {}),
        });
        failCallback(400, 'Microsoft sign-in did not complete');
        return;
      }

      // Exchange code for token. If the app reg is a confidential client we
      // attach a federated client_assertion minted by our UAMI (no secret).
      const tokenBody: Record<string, string> = {
        client_id: cfg.appRegClientId,
        grant_type: 'authorization_code',
        code,
        redirect_uri: redirectUri,
        code_verifier: stash.codeVerifier,
        scope: 'openid profile email',
      };
      try {
        const assertion = await getFederatedClientAssertion();
        if (assertion) {
          tokenBody.client_assertion_type =
            'urn:ietf:params:oauth:client-assertion-type:jwt-bearer';
          tokenBody.client_assertion = assertion;
        }
      } catch (err) {
        log.warn('[portal-auth] failed to mint federated client_assertion', {
          outcome: 'federated_assertion_failed',
          errorClass: safeErrorClass(err),
          error: sanitizeErrorMessage(err),
        });
        failCallback(500, 'failed to mint client_assertion via UAMI; check federated credential and TWIN_UAMI_CLIENT_ID');
        return;
      }
      let tokenRes: globalThis.Response;
      let tokenJson: { id_token?: unknown; error?: unknown };
      try {
        tokenRes = await fetch(
          `https://login.microsoftonline.com/${cfg.tenantId}/oauth2/v2.0/token`,
          {
            method: 'POST',
            headers: { 'content-type': 'application/x-www-form-urlencoded' },
            body: new URLSearchParams(tokenBody).toString(),
            signal: AbortSignal.timeout(30_000),
          },
        );
        tokenJson = await tokenRes.json() as typeof tokenJson;
        if (!tokenJson || typeof tokenJson !== 'object') throw new Error('Invalid token response');
      } catch (err) {
        log.warn('[portal-auth] token request failed', {
          outcome: 'unavailable', errorClass: safeErrorClass(err), error: sanitizeErrorMessage(err),
        });
        failCallback(502, 'Microsoft sign-in service unavailable; please retry');
        return;
      }
      if (!tokenRes.ok || typeof tokenJson.id_token !== 'string') {
        const idpCode = safeIdpErrorCode(tokenJson.error);
        log.warn('[portal-auth] token exchange failed', {
          status: tokenRes.status,
          ...(idpCode ? { idpCode } : {}),
          usedAssertion: tokenBody.client_assertion ? true : false,
        });
        failCallback(401, idpCode ? `token exchange failed: ${idpCode}` : 'token exchange failed');
        return;
      }
      // Validate ID token.
      try {
        const { payload } = await jwtVerify(tokenJson.id_token, jwks, {
          issuer: `https://login.microsoftonline.com/${cfg.tenantId}/v2.0`,
          audience: cfg.appRegClientId,
        });
        const oid = typeof payload.oid === 'string' ? payload.oid : null;
        const upn = typeof payload.preferred_username === 'string' ? payload.preferred_username : 'unknown';
        const name = typeof payload.name === 'string' ? payload.name : upn;
        const uti = typeof payload.uti === 'string' && payload.uti.length > 0 ? payload.uti : undefined;
        const audit = reqAudit(req);
        if (!oid) {
          failCallback(401, 'id token missing oid');
          return;
        }
        const session: PortalSession = {
          oid,
          upn,
          name,
          exp: Date.now() + SESSION_TTL_MS,
          authMode: 'browser',
          sessionId: randomBytes(16).toString('hex'),
        };
        try { session.generation = await sessions().generation(oid); }
        catch (error) { sessionUnavailable(res, error); return; }
        const cookieVal = signPayload(session, 'portal-session-v2');
        // Clear state cookie, set the normal top-level browser session cookie.
        res.setHeader('Set-Cookie', [
          cookieAttrs(STATE_COOKIE, '', 0),
          cookieAttrs(SESSION_COOKIE, cookieVal, Math.floor(SESSION_TTL_MS / 1000)),
        ]);
        log.info('[portal-auth] signed in', {
          outcome: 'authorized',
          oid,
          ...(uti ? { uti } : {}),
          ...audit,
        });
        // Fire the sign-in hook (e.g. UsersRepo.upsertSignIn). Best-effort —
        // hook errors must not block the redirect.
        try {
          hooks.onSignIn?.(session);
        } catch (err) {
          log.warn('[portal-auth] onSignIn hook threw', {
            outcome: 'hook_failed',
            errorClass: safeErrorClass(err),
            error: sanitizeErrorMessage(err),
          });
        }
        res.redirect(stash.target || '/portal');
      } catch (err) {
        log.warn('[portal-auth] id token verify failed', {
          outcome: 'rejected',
          ...reqAudit(req),
          errorClass: safeErrorClass(err),
          error: sanitizeErrorMessage(err),
        });
        failCallback(401, 'id token validation failed');
      }
    });
  };

  const parseCsrfForm = urlencoded({ extended: false, limit: '100kb' });
  const requireCsrf: AuthMiddleware['requireCsrf'] = (req, res, next) => {
    if (['GET', 'HEAD', 'OPTIONS'].includes(req.method.toUpperCase())) {
      next();
      return;
    }
    const session = (req as Request & { session?: PortalSession }).session;
    // Classification comes from authentication, not an attacker-supplied header.
    if (!session?.generation) {
      next();
      return;
    }
    const origin = typeof req.headers.origin === 'string' ? req.headers.origin : '';
    const fetchSite = typeof req.headers['sec-fetch-site'] === 'string' ? req.headers['sec-fetch-site'] : '';
    if (!isSameOriginUnsafeRequest(origin, fetchSite, cfg.publicBaseUrl)) {
      log.warn('[portal-auth] blocked unsafe cookie request', { outcome: 'blocked' });
      res.status(403).json({ error: 'cross-site request blocked' });
      return;
    }
    const validate = (): void => {
      const token = req.headers['x-twin-csrf'] ?? req.body?._csrf;
      if (typeof token !== 'string' || !/^[A-Za-z0-9_-]{43}$/.test(token)
        || !session?.csrfToken || !timingSafeEqual(Buffer.from(token), Buffer.from(session.csrfToken))) {
        log.warn('[portal-auth] blocked invalid CSRF proof', { outcome: 'blocked' });
        res.status(403).json({ error: 'invalid CSRF token; reload the page and retry' });
        return;
      }
      // Do not pass a form proof to business handlers or echo it in validation errors.
      if (req.body && typeof req.body === 'object') delete req.body._csrf;
      next();
    };
    // Multipart uploads require the header before upload buffering. Normal URL-encoded Portal forms use their body field.
    if (!req.headers['x-twin-csrf'] && req.is('application/x-www-form-urlencoded')) {
      parseCsrfForm(req, res, error => error ? next(error) : validate());
    } else {
      validate();
    }
  };

  return { requireSession, getSession, mountAuthRoutes, requireCsrf };
}

function sha256base64url(input: string): string {
  return createHash('sha256').update(input).digest('base64url');
}

/**
 * True when `req` is a top-level document navigation (the user typing a URL,
 * clicking a link, or being redirected back from AAD) — as opposed to a
 * sub-resource fetch or XHR triggered by an already-loaded page. Only such
 * navigations should kick off the OAuth redirect + state cookie; see
 * requireSession for why clobbering matters.
 *
 * Prefers the Fetch Metadata header `Sec-Fetch-Mode: navigate` (sent by all
 * current Chromium/Firefox/Safari). Falls back to an `Accept: text/html` GET
 * for clients that don't emit Fetch Metadata (older browsers, curl).
 */
export function isTopLevelNavigation(req: Request): boolean {
  if (req.method !== 'GET') return false;
  const mode = req.headers['sec-fetch-mode'];
  if (typeof mode === 'string' && mode.length > 0) {
    if (mode !== 'navigate') return false;
    // A nested iframe navigation also reports mode=navigate; restrict to the
    // top-level document so a framed sub-page can't initiate its own OAuth
    // redirect and clobber the state cookie.
    const dest = req.headers['sec-fetch-dest'];
    return typeof dest !== 'string' || dest === 'document';
  }
  const accept = String(req.headers['accept'] ?? '');
  return accept.includes('text/html');
}

export function isSameOriginUnsafeRequest(
  origin: string,
  fetchSite: string,
  publicBaseUrl: string,
): boolean {
  return origin === new URL(publicBaseUrl).origin && fetchSite === 'same-origin';
}

export function cookieAttrs(
  name: string,
  value: string,
  maxAgeSeconds: number,
  options: { sameSite?: 'Lax' | 'None'; partitioned?: boolean; path?: string } = {},
): string {
  const parts = [
    `${name}=${value}`,
    `Path=${options.path ?? '/'}`,
    `HttpOnly`,
    `Secure`,
    `SameSite=${options.sameSite ?? 'Lax'}`,
    `Max-Age=${Math.max(0, maxAgeSeconds)}`,
  ];
  if (options.partitioned) parts.push('Partitioned');
  return parts.join('; ');
}

export function isAdmin(
  session: PortalSession,
  cfg: AppConfig,
  dbAdmins: readonly string[] = [],
): boolean {
  // Admins are configured in TWO places:
  //   1. App setting TWIN_ADMINS (cfg.admins) — boot-time, requires restart.
  //   2. DB-backed admin_list (passed in `dbAdmins`) — hot-reloadable, edited
  //      from /portal/admin/settings by an existing admin.
  // Either source grants the role. Empty in both = no admins.
  for (const entry of cfg.admins) {
    if (matchesCreatorEntry(entry, session.upn, session.oid)) return true;
  }
  for (const entry of dbAdmins) {
    if (matchesCreatorEntry(entry, session.upn, session.oid)) return true;
  }
  return false;
}

export type UserRole = 'admin' | 'creator' | 'viewer';

/**
 * Highest-precedence role of `session`:
 *   admin  → matches any TWIN_ADMINS entry OR DB admin_list entry
 *   creator → matches any allowed-creators entry (and isn't admin)
 *   viewer → signed-in but neither
 *
 * Admins implicitly count as creators too (they bypass canCreate), but this
 * helper returns the strongest label for display purposes.
 */
export function userRole(
  session: PortalSession,
  cfg: AppConfig,
  allowedCreators: readonly string[],
  dbAdmins: readonly string[] = [],
): UserRole {
  if (isAdmin(session, cfg, dbAdmins)) return 'admin';
  for (const entry of allowedCreators) {
    if (matchesCreatorEntry(entry, session.upn, session.oid)) return 'creator';
  }
  return 'viewer';
}

/**
 * Whether `session` is allowed to register a new bot.
 *
 * Rules (in order):
 *  1. Admins always can.
 *  2. Otherwise, the session's UPN or OID must match an entry in `allowed`.
 *     Matching is case-insensitive; `*@domain` entries wildcard the UPN
 *     domain.
 *
 * The allowlist is the source of truth — there is no env-driven "open
 * tenant" fallback in this signature. Callers pass an empty array to lock
 * down registration entirely (admins still bypass).
 */
export function canCreate(
  session: PortalSession,
  cfg: AppConfig,
  allowed: readonly string[],
  matcher: (entry: string, upn: string, oid: string) => boolean,
): boolean {
  if (isAdmin(session, cfg)) return true;
  for (const entry of allowed) {
    if (matcher(entry, session.upn, session.oid)) return true;
  }
  return false;
}
