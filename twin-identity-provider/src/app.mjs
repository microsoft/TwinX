// Copyright (c) Microsoft Corporation.
// Licensed under the MIT License.

import express from 'express';
import { rateLimit } from 'express-rate-limit';
import { randomUUID } from 'node:crypto';
import { decodeJwt } from 'jose';

export const CONNECTOR_SCOPE = 'https://api.botframework.com/.default';
export const log = {
  info: (event, fields = {}) => process.stdout.write(`${JSON.stringify({ time: new Date().toISOString(), level: 'info', event, ...fields })}\n`),
  error: (event, fields = {}) => process.stderr.write(`${JSON.stringify({ time: new Date().toISOString(), level: 'error', event, ...fields })}\n`),
};

export function entraAudiences(audience) {
  const bare = String(audience ?? '').trim().replace(/^api:\/\//i, '');
  return bare ? [bare, `api://${bare}`] : [];
}

export function matchesEntraAudience(claimAud, audience) {
  const accepted = new Set(entraAudiences(audience).map((a) => a.toLowerCase()));
  if (accepted.size === 0) return false;
  const values = Array.isArray(claimAud) ? claimAud : typeof claimAud === 'string' ? [claimAud] : [];
  return values.some((v) => typeof v === 'string' && accepted.has(v.toLowerCase()));
}

function hasNonEmptyClaim(value) {
  if (typeof value === 'string') return value.trim().length > 0;
  if (Array.isArray(value)) return value.length > 0;
  return value !== undefined && value !== null;
}

// Error stacks are useful, but credentials must never enter App Service logs.
export function errorFields(error) {
  const scrub = (text) => String(text).replace(/eyJ[A-Za-z0-9_-]+\.[A-Za-z0-9_-]+\.[A-Za-z0-9_-]+/g, '[token]');
  return { error: scrub(error instanceof Error ? error.message : error), stack: error instanceof Error ? scrub(error.stack) : undefined };
}

export const IDP_DEFAULT_CSP =
  "default-src 'none'; base-uri 'none'; form-action 'none'; frame-ancestors 'none'";

export function createApp({
  verifyCaller, getToken, allowedCallerOid, providerId, serviceClientId, tenantId, audience,
  legacyBotAppId, deploymentId, strictAppClaims = false, logger = log,
}) {
  const app = express();
  app.disable('x-powered-by');
  app.use((req, res, next) => {
    const suppliedId = req.get('x-request-id');
    const requestId = /^[a-f0-9-]{36}$/i.test(suppliedId ?? '') ? suppliedId : randomUUID();
    const clientIp = String(req.headers['x-forwarded-for'] ?? '').split(',', 1)[0].trim()
      || req.ip
      || req.socket?.remoteAddress
      || '127.0.0.1';
    const userAgent = req.get('user-agent')?.trim() || undefined;
    const uriStem = (req.originalUrl || req.url || '/').split('?', 1)[0];
    res.locals.requestId = requestId;
    res.locals.reqAudit = { clientIp, ...(userAgent ? { userAgent } : {}), uriStem };
    res.set({
      'x-request-id': requestId,
      'Strict-Transport-Security': 'max-age=31536000',
      'X-Content-Type-Options': 'nosniff',
      'Cache-Control': 'no-store',
      'Content-Security-Policy': IDP_DEFAULT_CSP,
    });
    const started = Date.now();
    logger.info('request.received', { requestId, method: req.method, path: req.path, ...res.locals.reqAudit });
    res.on('finish', () => logger.info('request.completed', {
      requestId,
      status: res.statusCode,
      durationMs: Date.now() - started,
      ...res.locals.reqAudit,
      ...(res.locals.auditIdentity ?? {}),
    }));
    next();
  });
  const tokenRateLimit = rateLimit({
    windowMs: 60_000,
    limit: 1200,
    standardHeaders: true,
    legacyHeaders: false,
    validate: false,
  });
  app.get('/api/health', (_req, res) => {
    res.status(200).json({
      status: 'ok',
      service: 'twin-identity-provider',
      authValidator: 'jose',
      deploymentId,
      uptime: process.uptime(),
    });
  });
  app.post(['/v1/status', '/v1/token', '/v1/activity', '/api/token'], tokenRateLimit, async (req, res, next) => {
    const requestId = res.locals.requestId;
    const authorization = req.get('authorization');
    if (!authorization?.startsWith('Bearer ')) {
      logger.info('auth.rejected', { requestId, reason: 'missing_bearer' });
      res.status(401).json({ error: 'UNAUTHORIZED', requestId });
      return;
    }
    const token = authorization.slice(7).trim();
    if (!token) {
      logger.info('auth.rejected', { requestId, reason: 'missing_bearer' });
      res.status(401).json({ error: 'UNAUTHORIZED', requestId });
      return;
    }
    try {
      const claims = await verifyCaller(token);
      // User/delegated tokens and wrong-tenant/wrong-audience tokens are not service credentials, even if oid matches.
      const enforceStrict = Boolean(strictAppClaims);
      const hasCallerAppId = hasNonEmptyClaim(claims.azp) || hasNonEmptyClaim(claims.appid);
      if (
        (enforceStrict ? claims.tid !== tenantId : claims.tid !== undefined && claims.tid !== tenantId)
        || (audience && (enforceStrict || claims.aud !== undefined) && !matchesEntraAudience(claims.aud, audience))
        || claims.oid !== allowedCallerOid
        || hasNonEmptyClaim(claims.scp)
        || (enforceStrict ? claims.idtyp !== 'app' || !hasCallerAppId : claims.idtyp !== undefined && claims.idtyp !== 'app')
      ) {
        logger.info('auth.rejected', {
          requestId,
          validator: 'jose',
          reason: 'caller_not_allowed',
          callerOid: claims.oid,
        });
        res.status(403).json({ error: 'FORBIDDEN', requestId });
        return;
      }
      const uti = typeof claims.uti === 'string' && claims.uti.trim().length > 0 ? claims.uti.trim() : undefined;
      const appId = (typeof claims.azp === 'string' && claims.azp) || (typeof claims.appid === 'string' && claims.appid) || undefined;
      res.locals.auditIdentity = {
        callerOid: claims.oid,
        ...(appId ? { appId } : {}),
        ...(uti ? { uti } : {}),
      };
      logger.info('auth.accepted', {
        requestId,
        validator: 'jose',
        ...res.locals.auditIdentity,
        ...res.locals.reqAudit,
      });
      next();
    } catch (error) {
      logger.error('auth.failed', { requestId, validator: 'jose', ...errorFields(error) });
      res.status(401).json({ error: 'UNAUTHORIZED', requestId });
    }
  }, express.json({ limit: '2kb', strict: true }), async (req, res) => {
    const requestId = res.locals.requestId;
    const legacy = req.path === '/api/token';
    if ((!legacy && req.body?.providerId !== providerId) || (legacy && (!legacyBotAppId || req.body?.botAppId !== legacyBotAppId))) {
      logger.info('provider.rejected', { requestId, reason: 'group_mismatch' });
      res.status(403).json({ error: 'PROVIDER_MISMATCH', requestId });
      return;
    }
    if (req.path === '/v1/status') {
      res.json({ providerId, version: 1, purposes: ['connector', 'activity'] });
      return;
    }
    const botAppId = req.body?.botAppId;
    const purpose = legacy ? 'connector' : req.body?.purpose;
    if (typeof botAppId !== 'string' || !/^[a-f0-9]{8}-[a-f0-9]{4}-[a-f0-9]{4}-[a-f0-9]{4}-[a-f0-9]{12}$/.test(botAppId) ||
        botAppId === serviceClientId || purpose !== (req.path === '/v1/activity' ? 'activity' : 'connector') ||
        (legacy && req.body.scope !== CONNECTOR_SCOPE)) {
      logger.info('token.rejected', { requestId, reason: 'bot_or_scope_not_allowed' });
      res.status(403).json({ error: 'BOT_OR_SCOPE_NOT_ALLOWED', requestId });
      return;
    }
    const started = Date.now();
    const scope = purpose === 'activity' ? 'https://management.azure.com/.default' : CONNECTOR_SCOPE;
    logger.info('token.acquire.start', { requestId, providerId, botAppId, purpose });
    try {
      const token = await getToken(botAppId, scope);
      if (!token?.token || !Number.isFinite(token.expiresOnTimestamp) || token.expiresOnTimestamp <= Date.now()) {
        throw new Error('Managed identity returned no usable access token');
      }
      // Inspect only tokens just obtained from Azure: do not accept platform identity fallback.
      const claims = decodeJwt(token.token);
      if (String(claims.appid ?? claims.azp).toLowerCase() !== botAppId || claims.tid !== tenantId) throw new Error('Managed identity token identity mismatch');
      logger.info('token.acquire.success', { requestId, providerId, botAppId, purpose, durationMs: Date.now() - started, expiresAt: new Date(token.expiresOnTimestamp).toISOString() });
      res.json({ providerId, botAppId, purpose, ...(purpose === 'connector' ? { accessToken: token.token } : {}), expiresOnTimestamp: token.expiresOnTimestamp });
    } catch (error) {
      logger.error('token.acquire.failed', { requestId, botAppId, durationMs: Date.now() - started, ...errorFields(error) });
      const notReady = error instanceof Error && error.name === 'CredentialUnavailableError' &&
        error.message.includes('No User Assigned or Delegated Managed Identity found');
      if (notReady) res.set('Retry-After', '5');
      res.status(notReady ? 503 : 502).json({ error: notReady ? 'IDENTITY_NOT_READY' : 'TOKEN_ACQUISITION_FAILED', requestId });
    }
  });
  app.use((req, res) => {
    logger.info('request.not_found', { requestId: res.locals.requestId, method: req.method, path: req.path });
    res.status(404).json({ error: 'NOT_FOUND', requestId: res.locals.requestId });
  });
  app.use((error, _req, res, _next) => {
    logger.error('request.failed', { requestId: res.locals.requestId, ...errorFields(error) });
    const status = error.type === 'entity.too.large' ? 413 : error.type === 'entity.parse.failed' ? 400 : 500;
    res.status(status).json({ error: status === 500 ? 'INTERNAL_ERROR' : 'INVALID_BODY', requestId: res.locals.requestId });
  });
  return app;
}
