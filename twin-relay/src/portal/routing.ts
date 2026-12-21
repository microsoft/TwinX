// Copyright (c) Microsoft Corporation.
// Licensed under the MIT License.

import type { Request, RequestHandler } from 'express';
import type { PortalSession } from './auth.js';
import type { RoutingStore } from './routing-store.js';
import { getInstanceId } from '../shared/instance-config.js';
import { log } from '../shared/log.js';

type RouteReader = Pick<RoutingStore, 'getSettings' | 'isBypassed' | 'resolveUserRoute' | 'getInstance'>;

export interface PortalRouting {
  target(session: PortalSession, path: string): Promise<string | null>;
  page: RequestHandler;
}

export function forcesRouting(path: string): boolean {
  return new URL(path, 'https://portal.invalid').searchParams.get('forceRouting') === 'true';
}

export function safePortalPath(path: string): string {
  if (!path.startsWith('/portal') || path.startsWith('//') || /[\\\r\n]/.test(path)) return '/portal';
  const url = new URL(path, 'https://portal.invalid');
  if (url.origin !== 'https://portal.invalid' ||
    (url.pathname !== '/portal' && !url.pathname.startsWith('/portal/')) ||
    url.pathname.startsWith('/portal/auth/')) return '/portal';
  return url.pathname + (url.searchParams.get('forceRouting') === 'true' ? '?forceRouting=true' : '');
}

export function createPortalRouting(
  store: RouteReader,
  cfg: { publicBaseUrl: string; instanceId?: string },
  isAdmin: (session: PortalSession) => boolean,
): PortalRouting {
  const instanceId = cfg.instanceId ?? getInstanceId();
  const target = async (session: PortalSession, path: string): Promise<string | null> => {
    // Admin access must stay usable even when the shared directory needs repair.
    const forceRouting = forcesRouting(path);
    if (!forceRouting && isAdmin(session)) return null;
    const settings = await store.getSettings();
    if (!settings?.enabled) return null;
    const identity = session.upn && session.upn !== 'unknown'
      ? { userUpn: session.upn, displayName: session.name } : undefined;
    if (!forceRouting && await store.isBypassed(session.oid, identity)) return null;
    const local = await store.getInstance(instanceId);
    if (!local || new URL(local.baseUrl).origin !== new URL(cfg.publicBaseUrl).origin) {
      throw new Error('This portal instance does not match the routing directory');
    }
    const defaultTarget = await store.getInstance(settings.defaultInstanceId);
    if (defaultTarget && defaultTarget.instanceId !== instanceId
      && new URL(defaultTarget.baseUrl).origin === new URL(cfg.publicBaseUrl).origin) {
      throw new Error('Different portal instances cannot use the same origin');
    }
    const route = await store.resolveUserRoute(session.oid, identity, settings.defaultInstanceId);
    const destination = await store.getInstance(route.instanceId);
    if (!destination) throw new Error('The assigned portal instance is not registered');
    if (route.instanceId === instanceId) return null;
    if (new URL(destination.baseUrl).origin === new URL(cfg.publicBaseUrl).origin) {
      throw new Error('Different portal instances cannot use the same origin');
    }
    return new URL(safePortalPath(path), destination.baseUrl).href;
  };
  const page: RequestHandler = async (req, res, next) => {
    const session = (req as Request & { session: PortalSession }).session;
    if (req.method !== 'GET') {
      next();
      return;
    }
    try {
      const destination = await target(session, req.originalUrl);
      if (destination) {
        res.setHeader('Cache-Control', 'no-store');
        res.redirect(302, destination);
      }
      else next();
    } catch (err) {
      log.warn('[portal-routing] lookup failed', {
        instanceId, oid: session.oid, route: req.path, error: (err as Error).message,
      });
      res.status(503).send('Portal routing is unavailable. Please retry.');
    }
  };
  return { target, page };
}
