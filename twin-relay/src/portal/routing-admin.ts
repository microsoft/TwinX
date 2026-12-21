// Copyright (c) Microsoft Corporation.
// Licensed under the MIT License.

import express, { type Request, type Response, type RequestHandler, type Router } from 'express';
import type { PortalSession } from './auth.js';
import { csrfInput } from './csrf.js';
import { shell, esc, renderAdminTabs } from './pages.js';
import type { UsersRepo } from '../registry/users.js';
import {
  RoutingStoreError, normalizeRoutingInstanceId, normalizeRoutingUserOid, normalizeRoutingUpn,
  type RoutingStore, type RouteRule, type BypassRule, type RoutingSettings, type RoutingInstance,
} from './routing-store.js';
import { renderRoutingAdminPage } from './routing-admin-page.js';
import { log } from '../shared/log.js';

export interface RoutingAdminDeps {
  store: RoutingStore;
  isAdmin: (session: PortalSession) => boolean;
  showNetwork?: (session: PortalSession) => boolean;
  instanceId: string;
  users: Pick<UsersRepo, 'listAll'>;
  routePage?: RequestHandler;
}

const base = '/portal/admin/routing';
export const routingFormBody = express.urlencoded({ extended: false, limit: '16kb' });
const pageSize = 50;
type Identity = { userOid?: string; userUpn?: string; displayName?: string };

function paginate<T>(rows: T[], requested: unknown) {
  const totalPages = Math.max(1, Math.ceil(rows.length / pageSize));
  const number = Number(requested);
  const page = Number.isSafeInteger(number) && number > 0 ? Math.min(number, totalPages) : 1;
  return { items: rows.slice((page - 1) * pageSize, page * pageSize), page, total: rows.length, totalPages };
}

function matches(user: Identity, query: string): boolean {
  return [user.userUpn, user.displayName, user.userOid].some(value => value?.toLowerCase().includes(query.toLowerCase()));
}

function wantsJson(req: Request): boolean {
  return req.query.format === 'json' || req.query.queryformat === 'json'
    || (req.get('accept') ?? '').includes('application/json')
    || (req.get('content-type') ?? '').includes('application/json');
}

function bodyOf(req: Request): Record<string, unknown> {
  const body: unknown = req.body;
  if (typeof body !== 'object' || body === null || Array.isArray(body)) {
    throw new RoutingStoreError('An object or form body is required.', 'INVALID_INPUT', 400);
  }
  return body as Record<string, unknown>;
}

function booleanInput(value: unknown): boolean {
  if (value === true || value === 'true') return true;
  if (value === false || value === 'false') return false;
  throw new RoutingStoreError('Enabled must be true or false.', 'INVALID_INPUT', 400);
}

function text(value: unknown, label: string): string {
  if (typeof value !== 'string' || !value.trim()) throw new RoutingStoreError(`${label} is required.`, 'INVALID_INPUT', 400);
  return value.trim();
}

/** Portal administration of user routes and bypass is independent of bot state. */
export function registerRoutingAdminRoutes(router: Router, deps: RoutingAdminDeps): void {
  const { store, isAdmin, instanceId, users } = deps;
  const admin = express.Router();
  const sessionOf = (req: Request): PortalSession | undefined =>
    (req as Request & { session?: PortalSession }).session;

  function fail(req: Request, res: Response, error: unknown): void {
    const explicitStatus = typeof error === 'object' && error !== null
      ? ('statusCode' in error ? error.statusCode : 'status' in error ? error.status : undefined) : undefined;
    const status = typeof explicitStatus === 'number' && Number.isInteger(explicitStatus)
      && explicitStatus >= 400 && explicitStatus <= 599 ? explicitStatus : 503;
    const message = error instanceof RoutingStoreError ? error.message
      : status === 400 ? 'Invalid request body.' : 'Routing operation failed. Reload to check current state.';
    const code = error instanceof RoutingStoreError ? error.code : 'ROUTING_OPERATION_FAILED';
    if (!(error instanceof RoutingStoreError) || status >= 500) {
      log.error('[routing-admin] operation failed', {
        route: req.originalUrl.split('?')[0], status, error: error instanceof Error ? error.stack : String(error),
      });
    }
    res.status(status);
    if (wantsJson(req)) { res.json({ ok: false, error: message, code }); return; }
    const session = sessionOf(req);
    const body = `<div class="flash error" role="alert">${esc(message)}</div><p><a href="${base}">Return to routing</a></p>`;
    res.send(session ? shell('Routing error', session, body, { isAdmin: isAdmin(session) }) : body);
  }

  function saved(req: Request, res: Response, data: object): void {
    if (wantsJson(req)) res.json({ ok: true, ...data });
    else res.redirect(303, `${base}?saved=1`);
  }

  function localUsers() {
    return users.listAll().map(user => ({
      userOid: normalizeRoutingUserOid(user.oid),
      userUpn: user.upn && user.upn !== 'unknown' ? normalizeRoutingUpn(user.upn) : undefined,
      displayName: user.name,
    }));
  }

  function enrich<T extends Identity>(record: T): T {
    const user = record.userOid ? localUsers().find(user => user.userOid === record.userOid) : undefined;
    return { ...record, userUpn: record.userUpn ?? user?.userUpn, displayName: record.displayName ?? user?.displayName };
  }

  function isAdminIdentity(user: Identity): boolean {
    return isAdmin({ oid: user.userOid ?? '', upn: user.userUpn ?? '', name: user.displayName ?? '', exp: 0 });
  }

  function inputIdentity(body: Record<string, unknown>, existing?: RouteRule) {
    const userUpn = normalizeRoutingUpn(body.userUpn);
    const displayName = text(body.displayName, 'Name');
    if (displayName.length > 200) throw new RoutingStoreError('Name must be at most 200 characters.', 'INVALID_INPUT', 400);
    let userOid: string | undefined;
    if (body.userOid !== undefined && body.userOid !== '') {
      userOid = normalizeRoutingUserOid(body.userOid);
      const matchesExisting = existing?.userOid === userOid && existing.userUpn === userUpn;
      if (!matchesExisting) {
        const known = localUsers().filter(user => user.userUpn === userUpn);
        if (known.length !== 1 || known[0].userOid !== userOid) {
          throw new RoutingStoreError('The selected user no longer matches this sign-in email. Search again or enter the email manually.', 'USER_IDENTITY_MISMATCH', 409);
        }
      }
    }
    return { userUpn, displayName, ...(userOid ? { userOid } : {}) };
  }

  admin.use((req, res, next) => {
    const session = sessionOf(req);
    if (!session || !isAdmin(session)) {
      fail(req, res, new RoutingStoreError('Admin access is required.', 'ADMIN_REQUIRED', session ? 403 : 401));
      return;
    }
    res.set('Cache-Control', 'no-store');
    next();
  });
  admin.use(express.json({ limit: '16kb' }), routingFormBody);

  admin.get('/', (req, res, next) => wantsJson(req) || !deps.routePage ? next() : deps.routePage(req, res, next), async (req, res) => {
    let settings: RoutingSettings | null;
    let instances: RoutingInstance[];
    let routes: RouteRule[];
    let bypass: BypassRule[];
    try {
      [settings, instances, routes, bypass] = await Promise.all([
        store.getSettings(), store.listInstances(), store.listRouteRules(), store.listBypassRules(),
      ]);
    } catch (error) {
      const validationCodes = ['INVALID_ROUTING_DATA', 'INVALID_INSTANCE_ID', 'INVALID_INSTANCE_URL', 'INVALID_USER_OID', 'INVALID_USER_UPN'];
      if (!(error instanceof RoutingStoreError) || !validationCodes.includes(error.code)) throw error;
      const revision = await store.getSettingsRevision();
      if (!revision) throw error;
      log.error('[routing-admin] invalid shared configuration', { error: error.message });
      res.status(503);
      if (wantsJson(req)) { res.json({ ok: false, code: error.code, error: error.message, revision }); return; }
      res.send(shell('Repair routing settings', sessionOf(req)!, `
        ${renderAdminTabs('routing')}<div class="flash error" role="alert">${esc(error.message)}</div>
        <form method="POST" action="${base}/settings">
          ${csrfInput(sessionOf(req)?.csrfToken)}
          <input type="hidden" name="revision" value="${esc(revision)}"><input type="hidden" name="enabled" value="false">
          <label for="repair-default">Default instance ID</label><input id="repair-default" name="defaultInstanceId" value="0" required>
          <button type="submit">Disable routing</button>
        </form>`, { isAdmin: true }));
      return;
    }
    const filters = {
      q: typeof req.query.q === 'string' ? req.query.q.trim() : '',
      instanceId: typeof req.query.instanceId === 'string' ? req.query.instanceId : '',
    };
    const byIdentity = (a: Identity, b: Identity) => (a.userUpn || a.displayName || a.userOid || '').localeCompare(b.userUpn || b.displayName || b.userOid || '');
    const routePage = paginate(routes.map(enrich).filter(route => matches(route, filters.q)
      && (!filters.instanceId || route.instanceId === filters.instanceId)).sort(byIdentity), req.query.page);
    const bypassPage = paginate(bypass.map(enrich).filter(user => matches(user, filters.q)).sort(byIdentity), req.query.bypassPage);
    const data = {
      instanceId, settings, instances, filters,
      routes: routePage.items.map(route => ({ ...route, isAdmin: isAdminIdentity(route) })),
      bypass: bypassPage.items,
      pagination: { page: routePage.page, total: routePage.total, totalPages: routePage.totalPages },
      bypassPagination: { page: bypassPage.page, total: bypassPage.total, totalPages: bypassPage.totalPages },
      currentUserOid: sessionOf(req)!.oid, saved: req.query.saved === '1',
    };
    if (wantsJson(req)) { res.json({ ok: true, ...data }); return; }
    const session = sessionOf(req)!;
    res.send(renderRoutingAdminPage(session, data, deps.showNetwork?.(session)));
  });
  admin.get('/instances', async (_req, res) => {
    const [settings, instances] = await Promise.all([store.getSettings(), store.listInstances()]);
    res.json({ currentInstanceId: instanceId, defaultInstanceId: settings?.defaultInstanceId ?? null, instances });
  });
  admin.get('/users', (req, res) => {
    const q = typeof req.query.q === 'string' ? req.query.q.trim() : '';
    const result = paginate(localUsers().filter(user => matches(user, q))
      .sort((a, b) => (a.userUpn ?? a.displayName).localeCompare(b.userUpn ?? b.displayName)), req.query.page);
    res.json({ users: result.items, page: result.page, total: result.total, totalPages: result.totalPages });
  });
  admin.get('/route', async (req, res) => {
    const key = typeof req.query.userUpn === 'string'
      ? `upn:${encodeURIComponent(normalizeRoutingUpn(req.query.userUpn))}` : text(req.query.key, 'Rule key');
    const route = await store.getRouteRule(key);
    if (!route) throw new RoutingStoreError('No route exists for this user.', 'ROUTE_NOT_FOUND', 404);
    res.json(enrich(route));
  });
  admin.post('/route', async (req, res) => {
    const body = bodyOf(req);
    const key = body.key === undefined ? undefined : text(body.key, 'Rule key');
    const existing = key ? await store.getRouteRule(key) : undefined;
    if (key && !existing) throw new RoutingStoreError('This route no longer exists. Reload the list.', 'ROUTE_NOT_FOUND', 404);
    const identity = inputIdentity(body, existing ?? undefined);
    const findExisting = async () => await store.getRouteRule(`upn:${encodeURIComponent(identity.userUpn)}`)
      ?? (identity.userOid ? await store.getRouteRule(identity.userOid) : null);
    if (!key) {
      const duplicate = await findExisting();
      if (duplicate) {
        res.status(409).json({ ok: false, code: 'ROUTE_EXISTS', error: 'A route already exists for this user.', route: enrich(duplicate) });
        return;
      }
    }
    try {
      const route = await store.saveRouteRule({
        ...identity, ...(key ? { key } : {}), instanceId: normalizeRoutingInstanceId(body.instanceId),
      }, typeof body.revision === 'string' ? body.revision : undefined);
      saved(req, res, { route });
    } catch (error) {
      if (!key && error instanceof RoutingStoreError && error.code === 'ROUTING_CONFLICT') {
        const duplicate = await findExisting();
        if (duplicate) {
          res.status(409).json({ ok: false, code: 'ROUTE_EXISTS', error: 'A route already exists for this user.', route: enrich(duplicate) });
          return;
        }
      }
      throw error;
    }
  });
  admin.post('/bypass', async (req, res) => {
    const identity = inputIdentity(bodyOf(req));
    const bypass = await store.addBypassRule(identity);
    saved(req, res, { bypass });
  });
  admin.post('/route/delete', async (req, res) => {
    const body = bodyOf(req);
    await store.deleteRouteRule(text(body.key, 'Rule key'), text(body.revision, 'Route revision'));
    saved(req, res, {});
  });
  admin.post('/bypass/remove', async (req, res) => {
    const body = bodyOf(req);
    const key = body.key === undefined ? normalizeRoutingUserOid(body.userOid) : text(body.key, 'Bypass key');
    await store.removeBypassRule(key, typeof body.revision === 'string' ? body.revision : undefined);
    saved(req, res, {});
  });
  admin.post('/settings', async (req, res) => {
    const body = bodyOf(req);
    const settings = await store.updateSettings({
      enabled: booleanInput(body.enabled), defaultInstanceId: normalizeRoutingInstanceId(body.defaultInstanceId),
    }, text(body.revision, 'Settings revision'));
    saved(req, res, { settings });
  });
  // Keep old lookup links useful; all edits use the independent route/bypass APIs.
  admin.get('/lookup', async (req, res) => {
    const route = await store.getRoute(normalizeRoutingUserOid(req.query.userOid));
    if (wantsJson(req)) res.json({ ok: true, route });
    else res.redirect(303, `${base}${route?.userUpn ? `?q=${encodeURIComponent(route.userUpn)}` : ''}`);
  });
  admin.use((error: unknown, req: Request, res: Response, _next: express.NextFunction) => { fail(req, res, error); });
  router.use('/admin/routing', admin);
}
