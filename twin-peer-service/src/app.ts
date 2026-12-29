// Copyright (c) Microsoft Corporation.
// Licensed under the MIT License.

import { createHash } from 'node:crypto';
import express, {
  type ErrorRequestHandler,
  type Express,
  type Request,
} from 'express';
import { rateLimit } from 'express-rate-limit';
import type { AgentCard } from '@a2a-js/sdk';
import {
  agentCardHandler,
  jsonRpcHandler,
} from '@a2a-js/sdk/server/express';
import { relayPrincipal, type EntraBearerAuthenticator } from './auth.js';
import { HttpError, errorMessage } from './errors.js';
import { PeerA2ARequestHandler } from './a2a-handler.js';
import { PeerService } from './peer-service.js';
import { errorFields, peerLog, serviceBuild } from './log.js';
import type { PeerWorkersHealth } from './types.js';

function objectBody(request: Request): Record<string, unknown> {
  if (
    typeof request.body !== 'object' ||
    request.body === null ||
    Array.isArray(request.body)
  ) {
    throw new HttpError(400, 'JSON object body required');
  }
  return request.body as Record<string, unknown>;
}

export const PEER_DEFAULT_CSP =
  "default-src 'none'; base-uri 'none'; form-action 'none'; frame-ancestors 'none'";

export function createApp(options: {
  authenticator: EntraBearerAuthenticator;
  service: PeerService;
  agentCard: AgentCard;
  getWorkersHealth?: () => PeerWorkersHealth;
}): Express {
  const app = express();
  app.disable('x-powered-by');
  app.use((_request, response, next) => {
    response.set({
      'Strict-Transport-Security': 'max-age=31536000',
      'X-Content-Type-Options': 'nosniff',
      'Cache-Control': 'no-store',
      'Content-Security-Policy': PEER_DEFAULT_CSP,
    });
    next();
  });
  app.use(express.json({ limit: '256kb' }));
  app.use((request, response, next) => {
    const startedAtMs = Date.now();
    const clientIp = String(request.headers['x-forwarded-for'] ?? '').split(',', 1)[0].trim()
      || request.ip
      || request.socket?.remoteAddress
      || '127.0.0.1';
    const userAgent = request.get('user-agent')?.trim() || undefined;
    const uriStem = (request.originalUrl || request.url || '/').split('?', 1)[0];
    response.once('finish', () => {
      const auditIdentity = (response.locals.auditIdentity as Record<string, unknown> | undefined) ?? {};
      peerLog.info('peer-http', 'request.completed', {
        method: request.method,
        route: request.path,
        uriStem,
        statusCode: response.statusCode,
        latencyMs: Date.now() - startedAtMs,
        clientIp,
        ...(userAgent ? { userAgent } : {}),
        ...auditIdentity,
      });
    });
    next();
  });

  app.get('/healthz', (_request, response) => {
    const workers = options.getWorkersHealth?.();
    const healthy = !workers || (workers.retry.healthy && workers.task.healthy);
    response.status(healthy ? 200 : 503).json({
      status: healthy ? 'ok' : 'degraded',
      authValidator: 'jose',
      ...(workers ? { workers } : {}),
      ...serviceBuild,
    });
  });
  app.use(
    '/.well-known/agent-card.json',
    agentCardHandler({
      agentCardProvider: async () => options.agentCard,
      cache: { maxAge: 60 },
    }),
  );

  const peerAuthRateLimit = rateLimit({
    windowMs: 60_000,
    limit: 1200,
    standardHeaders: true,
    legacyHeaders: false,
    validate: false,
    keyGenerator: (request) => {
      const auth = request.headers.authorization;
      if (auth) return createHash('sha256').update(auth).digest('base64url').slice(0, 22);
      return request.ip ?? 'unknown';
    },
  });
  app.use(peerAuthRateLimit);
  app.use(options.authenticator.middleware);

  app.put('/v1/bots/:botId', async (request, response) => {
    const body = objectBody(request);
    const record = await options.service.registerBot(relayPrincipal(request).oid, {
      botId: request.params.botId,
      homeRelayUrl: body.homeRelayUrl,
      displayName: body.displayName,
      ownerOid: body.ownerOid,
      iconUrl: body.iconUrl,
      acceptPeerMessages: body.acceptPeerMessages,
    });
    response.json({
      botId: record.botId,
      displayName: record.displayName,
      ...(record.iconUrl ? { iconUrl: record.iconUrl } : {}),
      updatedAt: record.updatedAt,
    });
  });

  app.get('/v1/bots/:botId/reception', async (request, response) => {
    const enabled = await options.service.getReception(relayPrincipal(request).oid, request.params.botId);
    response.setHeader('Cache-Control', 'private, no-store');
    response.json({ enabled });
  });

  app.put('/v1/bots/:botId/reception', async (request, response) => {
    const enabled = await options.service.setReception(
      relayPrincipal(request).oid,
      request.params.botId,
      objectBody(request).enabled,
      objectBody(request).automatic,
    );
    response.setHeader('Cache-Control', 'private, no-store');
    response.json({ enabled });
  });

  app.get('/v1/bots/:botId/capability-card', async (request, response) => {
    const card = await options.service.getCapabilityCard(
      relayPrincipal(request).oid,
      request.params.botId,
    );
    if (!card) {
      response.status(404).json({ error: 'CAPABILITY_CARD_NOT_FOUND' });
      return;
    }
    response.setHeader('Cache-Control', 'private, no-store');
    response.json({ capabilityCard: card });
  });

  app.put('/v1/bots/:botId/capability-card', async (request, response) => {
    const body = objectBody(request);
    const card = await options.service.setCapabilityCard(
      relayPrincipal(request).oid,
      request.params.botId,
      {
        expectedVersion: body.expectedVersion,
        capabilities: body.capabilities,
        interests: body.interests,
        availability: body.availability,
        published: body.published,
      },
    );
    response.setHeader('Cache-Control', 'private, no-store');
    response.json({ capabilityCard: card });
  });

  app.put('/v1/bots/:botId/capability-card/migration', async (request, response) => {
    const result = await options.service.migrateCapabilityCard(
      relayPrincipal(request).oid,
      request.params.botId,
      objectBody(request).capabilityCard,
    );
    response.setHeader('Cache-Control', 'private, no-store');
    response.json(result);
  });

  app.put('/v1/participation', async (request, response) => {
    const body = objectBody(request);
    await options.service.reportParticipation(relayPrincipal(request).oid, {
      botId: body.botId,
      scopeId: body.scopeId,
      active: body.active,
    });
    response.status(204).end();
  });

  app.get('/v1/peers', async (request, response) => {
    if (request.query.includePresence !== undefined
      && request.query.includePresence !== 'true' && request.query.includePresence !== 'false') {
      throw new HttpError(400, 'includePresence must be true or false');
    }
    const peers = await options.service.listPeers(
      relayPrincipal(request).oid,
      request.query.botId,
      request.query.scopeId,
      request.query.includePresence === 'true',
    );
    response.json({ peers });
  });

  app.get('/v1/bots/:botId/memberships', async (request, response) => {
    const memberships = await options.service.listMemberships(
      relayPrincipal(request).oid,
      request.params.botId,
    );
    response.json({ memberships });
  });

  app.put('/v1/bots/:botId/scopes/:scopeId/display-name', async (request, response) => {
    const metadata = await options.service.setScopeDisplayName(
      relayPrincipal(request).oid,
      request.params.botId,
      request.params.scopeId,
      objectBody(request).displayName,
    );
    response.setHeader('Cache-Control', 'private, no-store');
    response.json({
      scopeId: metadata.scopeId,
      displayName: metadata.displayNameOverride,
      updatedAt: metadata.updatedAt,
    });
  });

  const a2aHandler = new PeerA2ARequestHandler(
    options.agentCard,
    options.service,
  );
  app.use(
    '/a2a',
    jsonRpcHandler({
      requestHandler: a2aHandler,
      userBuilder: async (request) => {
        const principal = relayPrincipal(request);
        return {
          isAuthenticated: true,
          userName: principal.oid,
        };
      },
    }),
  );

  app.use((_request, response) => {
    response.status(404).json({ error: 'not found' });
  });

  const errorHandler: ErrorRequestHandler = (error, request, response, _next) => {
    const status = error instanceof HttpError ? error.status : 500;
    peerLog.error('peer-http', 'request.rejected', {
      method: request.method,
      route: request.path,
      statusCode: status,
      decision: 'deny',
      ...errorFields(error),
    });
    response.status(status).json({
      error: status === 500 ? 'internal server error' : errorMessage(error),
    });
  };
  app.use(errorHandler);
  return app;
}
