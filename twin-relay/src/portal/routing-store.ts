// Copyright (c) Microsoft Corporation.
// Licensed under the MIT License.

import { DefaultAzureCredential } from '@azure/identity';
import { TableClient, odata, type TransactionAction } from '@azure/data-tables';
import { networkTableOptions } from '../shared/network-diagnostics.js';

export const USER_ROUTES_TABLE_NAME = 'userroutes';
export const ROUTE_CONFIG_TABLE_NAME = 'routeconfig';
export const USER_BYPASS_TABLE_NAME = 'userbypass';

export interface RoutingSettings {
  enabled: boolean;
  defaultInstanceId: string;
  revision: string;
}

export interface RoutingInstance {
  instanceId: string;
  baseUrl: string;
  revision?: string;
}

export interface RoutingIdentity {
  userUpn: string;
  displayName?: string;
}

export interface UserRoute extends Partial<RoutingIdentity> {
  userOid: string;
  instanceId: string;
  createdAt: string;
  source: 'init' | 'auto' | 'admin';
  revision?: string;
}

export interface RouteRule extends Omit<UserRoute, 'userOid' | 'revision'> {
  key: string;
  userOid?: string;
  revision: string;
}

export interface BypassRule extends Partial<RoutingIdentity> {
  key: string;
  userOid?: string;
  revision: string;
}

export interface SaveRouteRuleInput extends RoutingIdentity {
  key?: string;
  userOid?: string;
  displayName: string;
  instanceId: string;
}

export interface AddBypassRuleInput extends RoutingIdentity {
  userOid?: string;
  displayName: string;
}

export type RoutingResolution =
  | { kind: 'disabled' | 'bypass'; route?: never; target?: never }
  | { kind: 'routed'; route: UserRoute; target: RoutingInstance };

export type RoutingDecision =
  | { kind: 'disabled' | 'bypass'; route?: never; target?: never }
  | { kind: 'local' | 'redirect'; route: UserRoute; target: RoutingInstance };

export interface RoutingStore {
  getSettings(): Promise<RoutingSettings | null>;
  getSettingsRevision(): Promise<string | null>;
  updateSettings(input: Pick<RoutingSettings, 'enabled' | 'defaultInstanceId'>, expectedRevision: string): Promise<RoutingSettings>;
  listInstances(): Promise<RoutingInstance[]>;
  getInstance(instanceId: string): Promise<RoutingInstance | null>;
  getRoute(userOid: string): Promise<UserRoute | null>;
  getRouteByUpn(userUpn: string): Promise<UserRoute | null>;
  listRoutes(): Promise<UserRoute[]>;
  listRouteRules(): Promise<RouteRule[]>;
  getRouteRule(key: string): Promise<RouteRule | null>;
  saveRouteRule(input: SaveRouteRuleInput, expectedRevision?: string): Promise<RouteRule>;
  deleteRouteRule(key: string, expectedRevision?: string): Promise<void>;
  resolveUserRoute(userOid: string, identity: RoutingIdentity | undefined, defaultInstanceId: string): Promise<UserRoute>;
  listBypassRules(): Promise<BypassRule[]>;
  addBypassRule(input: AddBypassRuleInput): Promise<BypassRule>;
  removeBypassRule(key: string, revision?: string): Promise<void>;
  rememberIdentity(userOid: string, identity: RoutingIdentity): Promise<void>;
  assignRoute(userOid: string, instanceId: string, source: UserRoute['source'], identity?: RoutingIdentity): Promise<UserRoute>;
  listBypass(): Promise<string[]>;
  listBypassUsers(): Promise<({ userOid: string } & Partial<RoutingIdentity>)[]>;
  isBypassed(userOid: string, identity?: RoutingIdentity): Promise<boolean>;
  addBypass(userOid: string, identity?: RoutingIdentity): Promise<void>;
  removeBypass(userOid: string): Promise<void>;
  resolve(userOid: string): Promise<RoutingResolution>;
  decide(userOid: string, currentInstanceId: string, publicBaseUrl: string): Promise<RoutingDecision>;
}

export class RoutingStoreError extends Error {
  constructor(message: string, readonly code: string, readonly statusCode = 503) {
    super(message);
    this.name = 'RoutingStoreError';
  }
}

export class RoutingConflictError extends RoutingStoreError {
  constructor() {
    super('Routing rule or settings changed. Reload and retry.', 'ROUTING_CONFLICT', 409);
    this.name = 'RoutingConflictError';
  }
}

export function normalizeRoutingInstanceId(value: unknown): string {
  if (typeof value !== 'string' || !/^(0|[1-9]\d*)$/.test(value)) {
    throw new RoutingStoreError('Instance ID must be 0 or a positive integer string.', 'INVALID_INSTANCE_ID', 400);
  }
  return value;
}

export function normalizeRoutingUserOid(value: unknown): string {
  if (typeof value !== 'string' || !/^[0-9a-f]{8}-[0-9a-f]{4}-[0-9a-f]{4}-[0-9a-f]{4}-[0-9a-f]{12}$/i.test(value.trim())) {
    throw new RoutingStoreError('A valid user object ID is required.', 'INVALID_USER_OID', 400);
  }
  return value.trim().toLowerCase();
}

export function normalizeRoutingUpn(value: unknown): string {
  if (typeof value !== 'string' || !/^[^\s@*?\u0000-\u001f\u007f-\u009f]+@[^\s@*?\u0000-\u001f\u007f-\u009f]+$/.test(value.trim())) {
    throw new RoutingStoreError('A user email is required; wildcards are not allowed.', 'INVALID_USER_UPN', 400);
  }
  return value.trim().toLowerCase();
}

function normalizeIdentity(identity: RoutingIdentity): RoutingIdentity {
  const userUpn = normalizeRoutingUpn(identity.userUpn);
  if (identity.displayName !== undefined && typeof identity.displayName !== 'string') {
    throw new RoutingStoreError('Display name must be a string.', 'INVALID_IDENTITY', 400);
  }
  return { userUpn, ...(identity.displayName?.trim() ? { displayName: identity.displayName.trim() } : {}) };
}

function identityFromEntity(entity: Entity): Partial<RoutingIdentity> {
  if (entity.userUpn === undefined) {
    if (entity.displayName !== undefined) corrupt('Display name has no associated UPN.');
    return {};
  }
  const userUpn = normalizeRoutingUpn(entity.userUpn);
  if (userUpn !== entity.userUpn || (entity.displayName !== undefined && typeof entity.displayName !== 'string')) {
    corrupt('Routing identity metadata is malformed.');
  }
  return { userUpn, ...(typeof entity.displayName === 'string' ? { displayName: entity.displayName } : {}) };
}

function aliasOid(entity: Entity, userUpn: string): string {
  const userOid = normalizeRoutingUserOid(entity.userOid);
  if (entity.rowKey !== `upn:${encodeURIComponent(userUpn)}` || entity.userUpn !== userUpn
    || entity.userOid !== userOid || entity.instanceId !== undefined) corrupt('Invalid routing UPN alias.');
  return userOid;
}

function identityConflict(): never {
  throw new RoutingStoreError('UPN is already bound to a different user object ID.', 'IDENTITY_CONFLICT', 409);
}

/** Catalog origins are trusted configuration, never a user-provided redirect URL. */
export function normalizeRoutingBaseUrl(value: unknown): string {
  if (typeof value !== 'string' || value !== value.trim() || /[\s\\?#@]/.test(value)) {
    throw new RoutingStoreError('Instance URL must be an HTTPS origin.', 'INVALID_INSTANCE_URL', 400);
  }
  let url: URL;
  try {
    url = new URL(value);
  } catch {
    throw new RoutingStoreError('Instance URL must be an HTTPS origin.', 'INVALID_INSTANCE_URL', 400);
  }
  if (url.protocol !== 'https:' || url.username || url.password || url.pathname !== '/'
    || !/^https:\/\/[^/]+\/?$/i.test(value)) {
    throw new RoutingStoreError('Instance URL must be an HTTPS origin without credentials or path.', 'INVALID_INSTANCE_URL', 400);
  }
  return url.origin;
}

type Entity = Record<string, unknown>;
export type RoutingTableClient = Pick<TableClient,
  'getEntity' | 'listEntities' | 'createEntity' | 'updateEntity' | 'deleteEntity' | 'submitTransaction'>;

function storageErrorIs(error: unknown, status: number, codes: string[]): boolean {
  if (typeof error !== 'object' || error === null || !('statusCode' in error) || error.statusCode !== status) return false;
  if ('code' in error && typeof error.code === 'string' && codes.includes(error.code)) return true;
  if ('details' in error && typeof error.details === 'object' && error.details !== null
    && 'errorCode' in error.details && typeof error.details.errorCode === 'string') {
    return codes.includes(error.details.errorCode);
  }
  if ('details' in error && typeof error.details === 'object' && error.details !== null
    && 'odataError' in error.details && typeof error.details.odataError === 'object' && error.details.odataError !== null
    && 'code' in error.details.odataError && typeof error.details.odataError.code === 'string') {
    return codes.includes(error.details.odataError.code);
  }
  return false;
}

function missingEntity(error: unknown): boolean {
  return storageErrorIs(error, 404, ['ResourceNotFound', 'EntityNotFound', 'TableNotFound']);
}

function corrupt(message: string): never {
  throw new RoutingStoreError(message, 'INVALID_ROUTING_DATA');
}

function revision(entity: { etag?: unknown }): string {
  if (typeof entity.etag !== 'string' || !entity.etag || entity.etag === '*') {
    return corrupt('Routing settings have no usable ETag.');
  }
  return entity.etag;
}

function instanceFromEntity(entity: Entity): RoutingInstance {
  const instanceId = normalizeRoutingInstanceId(entity.instanceId);
  if (entity.rowKey !== `instance:${instanceId}`) corrupt('Instance catalog key does not match its ID.');
  return {
    instanceId,
    baseUrl: normalizeRoutingBaseUrl(entity.baseUrl),
    ...(typeof entity.etag === 'string' ? { revision: entity.etag } : {}),
  };
}

function routeFromEntity(entity: Entity): UserRoute {
  const userOid = normalizeRoutingUserOid(entity.rowKey);
  if (entity.rowKey !== userOid) corrupt('Route user object ID is not normalized.');
  if (entity.userOid !== undefined && entity.userOid !== userOid) corrupt('Route identity does not match its object ID.');
  if (typeof entity.createdAt !== 'string' || !Number.isFinite(Date.parse(entity.createdAt))
    || !/^\d{4}-\d{2}-\d{2}T.*(?:Z|[+-]\d{2}:\d{2})$/.test(entity.createdAt)) {
    corrupt('Route creation timestamp must be an ISO date string.');
  }
  if (entity.source !== 'init' && entity.source !== 'auto' && entity.source !== 'admin') corrupt('Invalid route source.');
  return {
    userOid, instanceId: normalizeRoutingInstanceId(entity.instanceId),
    createdAt: entity.createdAt, source: entity.source, ...identityFromEntity(entity),
    ...(typeof entity.etag === 'string' ? { revision: revision(entity) } : {}),
  };
}

function upnKey(userUpn: string): string {
  return `upn:${encodeURIComponent(normalizeRoutingUpn(userUpn))}`;
}

function ruleKey(key: string, bypass = false): string {
  if (typeof key !== 'string') throw new RoutingStoreError('Rule key is required.', 'INVALID_RULE_KEY', 400);
  if (key.startsWith('upn:')) {
    let upn: string;
    try { upn = decodeURIComponent(key.slice(4)); }
    catch { throw new RoutingStoreError('Invalid rule key.', 'INVALID_RULE_KEY', 400); }
    if (upnKey(upn) !== key) throw new RoutingStoreError('Invalid rule key.', 'INVALID_RULE_KEY', 400);
    return key;
  }
  return bypass ? `bypass:${normalizeRoutingUserOid(key.replace(/^bypass:/, ''))}` : normalizeRoutingUserOid(key);
}

function manual(entity: Entity): boolean {
  return String(entity.rowKey).startsWith('upn:') && entity.userOid === undefined;
}

function activeRoute(entity: Entity | null): entity is Entity {
  return entity !== null && entity.deleted !== true;
}

function routeRule(entity: Entity): RouteRule {
  if (!manual(entity)) return { ...routeFromEntity(entity), key: String(entity.rowKey), revision: revision(entity) };
  const identity = identityFromEntity(entity);
  if (!identity.userUpn || entity.rowKey !== upnKey(identity.userUpn)) corrupt('Invalid manual route key.');
  // Reuse canonical validation without persisting a fabricated identity.
  const { userOid: _, ...route } = routeFromEntity({ ...entity, rowKey: '00000000-0000-0000-0000-000000000000' });
  return { ...route, key: String(entity.rowKey), revision: revision(entity) };
}

function bypassRule(entity: Entity): BypassRule {
  const identity = identityFromEntity(entity);
  if (manual(entity)) {
    if (!identity.userUpn || entity.rowKey !== upnKey(identity.userUpn)) corrupt('Invalid manual bypass key.');
    return { key: String(entity.rowKey), ...identity, revision: revision(entity) };
  }
  const userOid = normalizeRoutingUserOid(entity.userOid);
  if (entity.userOid !== userOid || entity.rowKey !== `bypass:${userOid}`) corrupt('Invalid bypass identity.');
  return { key: String(entity.rowKey), userOid, ...identity, revision: revision(entity) };
}

function contention(error: unknown): boolean {
  return (typeof error === 'object' && error !== null && 'statusCode' in error && error.statusCode === 412)
    || storageErrorIs(error, 409, ['EntityAlreadyExists', 'UpdateConditionNotSatisfied']);
}

export class TableRoutingStore implements RoutingStore {
  constructor(
    private readonly tenantId: string,
    private readonly routes: RoutingTableClient,
    private readonly config: RoutingTableClient,
    private readonly bypass: RoutingTableClient,
  ) {
    if (!tenantId || /[\\/?#\u0000-\u001f\u007f-\u009f]/.test(tenantId)) {
      throw new RoutingStoreError('A valid tenant ID is required.', 'INVALID_TENANT_ID', 400);
    }
  }

  private async read(client: RoutingTableClient, rowKey: string): Promise<Entity | null> {
    try {
      const entity = await client.getEntity<Entity>(this.tenantId, rowKey);
      if (entity.partitionKey !== this.tenantId || entity.rowKey !== rowKey) corrupt('Routing entity key mismatch.');
      return entity;
    } catch (error) {
      if (missingEntity(error)) return null;
      throw error;
    }
  }

  async getSettings(): Promise<RoutingSettings | null> {
    const entity = await this.read(this.config, 'settings');
    if (!entity) return null;
    if (typeof entity.enabled !== 'boolean') corrupt('Routing enabled flag must be a boolean.');
    return {
      enabled: entity.enabled, defaultInstanceId: normalizeRoutingInstanceId(entity.defaultInstanceId),
      revision: revision(entity),
    };
  }

  async getSettingsRevision(): Promise<string | null> {
    const entity = await this.read(this.config, 'settings');
    return entity ? revision(entity) : null;
  }

  async updateSettings(input: Pick<RoutingSettings, 'enabled' | 'defaultInstanceId'>, expectedRevision: string): Promise<RoutingSettings> {
    if (typeof input.enabled !== 'boolean') throw new RoutingStoreError('Enabled must be a boolean.', 'INVALID_SETTINGS', 400);
    const defaultInstanceId = normalizeRoutingInstanceId(input.defaultInstanceId);
    if (typeof expectedRevision !== 'string' || !expectedRevision.trim() || expectedRevision === '*') {
      throw new RoutingConflictError();
    }
    if (input.enabled) await this.requireInstance(defaultInstanceId);
    try {
      const saved = await this.config.updateEntity({
        partitionKey: this.tenantId, rowKey: 'settings', enabled: input.enabled, defaultInstanceId,
      }, 'Merge', { etag: expectedRevision });
      return { enabled: input.enabled, defaultInstanceId, revision: revision(saved) };
    } catch (error) {
      // Azure Table endpoints vary in the error-code spelling; HTTP 412 on
      // this conditional update still unambiguously means a stale revision.
      if ((typeof error === 'object' && error !== null && 'statusCode' in error && error.statusCode === 412)
        || storageErrorIs(error, 409, ['EntityAlreadyExists', 'UpdateConditionNotSatisfied'])) {
        throw new RoutingConflictError();
      }
      throw error;
    }
  }

  private async list(prefix: string): Promise<Entity[]> {
    const entities: Entity[] = [];
    try {
      const filter = odata`PartitionKey eq ${this.tenantId} and RowKey ge ${prefix} and RowKey lt ${prefix.slice(0, -1) + ';'}`;
      for await (const entity of this.config.listEntities<Entity>({ queryOptions: { filter } })) {
        if (entity.partitionKey !== this.tenantId || typeof entity.rowKey !== 'string' || !entity.rowKey.startsWith(prefix)) {
          corrupt('Routing list returned an unexpected entity key.');
        }
        entities.push(entity);
      }
    } catch (error) {
      if (storageErrorIs(error, 404, ['TableNotFound'])) return [];
      throw error;
    }
    return entities;
  }

  async listInstances(): Promise<RoutingInstance[]> {
    return (await this.list('instance:')).map(instanceFromEntity);
  }

  async getInstance(instanceId: string): Promise<RoutingInstance | null> {
    const entity = await this.read(this.config, `instance:${normalizeRoutingInstanceId(instanceId)}`);
    return entity ? instanceFromEntity(entity) : null;
  }

  private async requireInstance(instanceId: string): Promise<RoutingInstance> {
    const instance = await this.getInstance(instanceId);
    if (!instance) throw new RoutingStoreError(`Unknown routing instance: ${instanceId}`, 'UNKNOWN_INSTANCE');
    return instance;
  }

  async getRoute(userOid: string): Promise<UserRoute | null> {
    const entity = await this.read(this.routes, normalizeRoutingUserOid(userOid));
    return activeRoute(entity) ? routeFromEntity(entity) : null;
  }

  async getRouteByUpn(userUpn: string): Promise<UserRoute | null> {
    userUpn = normalizeRoutingUpn(userUpn);
    const alias = await this.read(this.routes, upnKey(userUpn));
    return alias && !manual(alias) ? this.getRoute(aliasOid(alias, userUpn)) : null;
  }

  private async all(client: RoutingTableClient): Promise<Entity[]> {
    const entities: Entity[] = [];
    try {
      for await (const entity of client.listEntities<Entity>({
        queryOptions: { filter: odata`PartitionKey eq ${this.tenantId}` },
      })) {
        if (entity.partitionKey !== this.tenantId || typeof entity.rowKey !== 'string') corrupt('Unexpected route key.');
        entities.push(entity);
      }
    } catch (error) {
      if (storageErrorIs(error, 404, ['TableNotFound'])) return [];
      throw error;
    }
    return entities;
  }

  async listRouteRules(): Promise<RouteRule[]> {
    const rules: RouteRule[] = [];
    for (const entity of await this.all(this.routes)) {
      if (!activeRoute(entity)) continue;
      if (String(entity.rowKey).startsWith('upn:') && !manual(entity)) {
        aliasOid(entity, normalizeRoutingUpn(entity.userUpn));
      } else rules.push(routeRule(entity));
    }
    return rules;
  }

  async listRoutes(): Promise<UserRoute[]> {
    return (await this.listRouteRules()).filter(rule => rule.userOid !== undefined)
      .map(({ key: _, ...rule }) => rule as UserRoute);
  }

  async getRouteRule(key: string): Promise<RouteRule | null> {
    const entity = await this.read(this.routes, ruleKey(key));
    if (!activeRoute(entity)) return null;
    if (key.startsWith('upn:') && !manual(entity)) {
      return this.getRouteRule(aliasOid(entity, normalizeRoutingUpn(entity.userUpn)));
    }
    return routeRule(entity);
  }

  private alias(userOid: string, identity: RoutingIdentity): Entity & { partitionKey: string; rowKey: string } {
    return { partitionKey: this.tenantId, rowKey: upnKey(identity.userUpn), userOid, userUpn: identity.userUpn };
  }

  private async checkAlias(client: RoutingTableClient, userOid: string, identity: RoutingIdentity): Promise<Entity | null> {
    const alias = await this.read(client, upnKey(identity.userUpn));
    if (alias && !manual(alias) && aliasOid(alias, identity.userUpn) !== userOid) identityConflict();
    if (alias?.verifiedUserOid !== undefined && normalizeRoutingUserOid(alias.verifiedUserOid) !== userOid) identityConflict();
    return alias;
  }

  private async claimIdentity(userOid: string, identity: RoutingIdentity): Promise<void> {
    // Both tables serialize verified identity claims through the existing route
    // alias. A pending route reserves only the OID: bypass never assigns a home.
    for (let attempt = 0; attempt < 5; attempt++) {
      const alias = await this.checkAlias(this.routes, userOid, identity);
      if (alias && (!manual(alias) || alias.verifiedUserOid === userOid)) return;
      try {
        if (alias) {
          const actions: TransactionAction[] = [['update', {
            partitionKey: this.tenantId, rowKey: upnKey(identity.userUpn), verifiedUserOid: userOid,
          }, 'Merge', { etag: revision(alias) }]];
          if (alias.deleted === true && !await this.read(this.routes, userOid)) {
            actions.push(['create', {
              partitionKey: this.tenantId, rowKey: userOid, userOid, ...identity, deleted: true,
            }]);
          }
          await this.transaction(this.routes, actions);
        } else {
          await this.routes.createEntity(this.alias(userOid, identity));
        }
        return;
      } catch (error) {
        if (!(error instanceof RoutingConflictError) && !contention(error)) throw error;
      }
    }
    throw new RoutingConflictError();
  }

  private async transaction(client: RoutingTableClient, actions: TransactionAction[]): Promise<void> {
    try {
      await client.submitTransaction(actions);
    } catch (error) {
      if (contention(error)) throw new RoutingConflictError();
      throw error;
    }
  }

  private async enrich(client: RoutingTableClient, entity: Entity, identity: RoutingIdentity): Promise<void> {
    if (entity.userUpn === identity.userUpn
      && (identity.displayName === undefined || entity.displayName === identity.displayName)) return;
    try {
      await client.updateEntity({
        partitionKey: this.tenantId, rowKey: String(entity.rowKey), ...identity,
      }, 'Merge', { etag: revision(entity) });
    } catch (error) {
      if (typeof error === 'object' && error !== null && 'statusCode' in error && error.statusCode === 412) {
        throw new RoutingStoreError('Routing identity changed concurrently. Retry with the authenticated identity.', 'IDENTITY_UPDATE_CONFLICT', 409);
      }
      throw error;
    }
  }

  /** Accept only an authenticated identity or a known user from this instance's UsersRepo. */
  async rememberIdentity(userOid: string, identity: RoutingIdentity): Promise<void> {
    userOid = normalizeRoutingUserOid(userOid);
    identity = normalizeIdentity(identity);
    const alias = await this.checkAlias(this.routes, userOid, identity);
    await this.checkAlias(this.bypass, userOid, identity);
    if (alias && manual(alias) && activeRoute(alias)) {
      // Only a verified login may consume a pending email rule, never admin input.
      await this.resolveUserRoute(userOid, identity, String(alias.instanceId));
    } else if (alias && manual(alias)) {
      await this.claimIdentity(userOid, identity);
    } else if (!alias) {
      try {
        await this.routes.createEntity(this.alias(userOid, identity));
      } catch (error) {
        if (!storageErrorIs(error, 409, ['EntityAlreadyExists'])) throw error;
        const winner = await this.checkAlias(this.routes, userOid, identity);
        if (!winner || manual(winner)) throw new RoutingConflictError();
      }
    }
    const home = await this.read(this.routes, userOid);
    if (home) {
      if (activeRoute(home)) routeFromEntity(home);
      await this.enrich(this.routes, home, identity);
    }
    const bypass = await this.readBypass(`bypass:${userOid}`);
    if (bypass) {
      bypassRule(bypass);
      await this.enrich(this.bypass, bypass, identity);
    }
  }

  async saveRouteRule(input: SaveRouteRuleInput, expectedRevision?: string): Promise<RouteRule> {
    const identity = normalizeIdentity(input);
    if (typeof input.displayName !== 'string') throw new RoutingStoreError('Display name is required.', 'INVALID_IDENTITY', 400);
    const instanceId = normalizeRoutingInstanceId(input.instanceId);
    await this.requireInstance(instanceId);
    const alias = await this.read(this.routes, upnKey(identity.userUpn));
    const boundOid = alias && !manual(alias) ? aliasOid(alias, identity.userUpn) : undefined;
    const userOid = input.userOid === undefined ? boundOid : normalizeRoutingUserOid(input.userOid);
    if (boundOid && userOid !== boundOid) identityConflict();
    if (userOid && alias?.verifiedUserOid !== undefined && alias.verifiedUserOid !== userOid) identityConflict();
    const key = input.key === undefined ? userOid ?? upnKey(identity.userUpn) : ruleKey(input.key);
    let resolvedKey = key;
    let current = await this.read(this.routes, key);
    if (current && key.startsWith('upn:') && !manual(current)) {
      resolvedKey = aliasOid(current, normalizeRoutingUpn(current.userUpn));
      current = await this.read(this.routes, resolvedKey);
    }
    const existing = activeRoute(current) ? routeRule(current) : null;
    if (existing) {
      if (!expectedRevision || expectedRevision === '*' || existing.revision !== expectedRevision) throw new RoutingConflictError();
    } else if (expectedRevision !== undefined) throw new RoutingConflictError();
    const canonicalOid = existing?.userOid ?? (resolvedKey.startsWith('upn:') ? undefined : normalizeRoutingUserOid(resolvedKey));
    if (canonicalOid && userOid && canonicalOid !== userOid) identityConflict();
    if (canonicalOid) {
      await this.checkAlias(this.bypass, canonicalOid, identity);
      if (current?.userUpn && current.userUpn !== identity.userUpn && boundOid !== canonicalOid) identityConflict();
      if (!input.userOid && boundOid !== canonicalOid && current?.userUpn !== identity.userUpn) identityConflict();
      if (alias && manual(alias) && activeRoute(alias) && key !== String(alias.rowKey)) throw new RoutingConflictError();
    } else if (key !== upnKey(identity.userUpn)) {
      throw new RoutingStoreError('A pending rule email cannot be renamed.', 'INVALID_RULE_KEY', 400);
    }
    const rowKey = existing?.key ?? canonicalOid ?? key;
    const entity = {
      partitionKey: this.tenantId, rowKey, instanceId, ...identity, deleted: false,
      source: 'admin', createdAt: existing?.createdAt ?? new Date().toISOString(),
      ...(canonicalOid ? { userOid: canonicalOid } : {}),
    };
    const actions: TransactionAction[] = [
      current ? ['update', entity, 'Merge', { etag: revision(current) }] : ['create', entity],
    ];
    if (canonicalOid && !alias) actions.push(['create', this.alias(canonicalOid, identity)]);
    else if (canonicalOid && alias && manual(alias)) {
      actions.push(['update', this.alias(canonicalOid, identity), 'Replace', { etag: revision(alias) }]);
    }
    await this.transaction(this.routes, actions);
    const saved = await this.getRouteRule(rowKey);
    if (!saved) throw new RoutingConflictError();
    return saved;
  }

  async deleteRouteRule(key: string, expectedRevision?: string): Promise<void> {
    key = ruleKey(key);
    let entity = await this.read(this.routes, key);
    if (entity && key.startsWith('upn:') && !manual(entity)) {
      key = aliasOid(entity, normalizeRoutingUpn(entity.userUpn));
      entity = await this.read(this.routes, key);
    }
    if (!activeRoute(entity)) {
      if (expectedRevision !== undefined) throw new RoutingConflictError();
      return;
    }
    const rule = routeRule(entity);
    if (expectedRevision !== undefined && expectedRevision !== revision(entity)) throw new RoutingConflictError();
    const userOid = rule.userOid ?? (entity.verifiedUserOid === undefined
      ? undefined : normalizeRoutingUserOid(entity.verifiedUserOid));
    const targets = new Map([[key, entity]]);
    if (userOid) {
      for (const pending of await this.all(this.routes)) {
        if (!targets.has(String(pending.rowKey)) && manual(pending)
          && pending.verifiedUserOid === userOid && activeRoute(pending)) {
          routeRule(pending);
          targets.set(String(pending.rowKey), pending);
        }
      }
      if (!targets.has(userOid)) {
        const home = await this.read(this.routes, userOid);
        if (home) {
          if (activeRoute(home)) routeFromEntity(home);
          targets.set(userOid, home);
        }
      }
    }
    // Keep identity-only tombstones: aliases still reject UPN reuse, and
    // insert-only legacy preparation cannot bring back a deleted destination.
    const actions: TransactionAction[] = [...targets].map(([rowKey, old]) => ['update', {
      partitionKey: this.tenantId, rowKey, deleted: true, ...identityFromEntity(old),
      ...(old.userOid === undefined ? {} : { userOid: old.userOid }),
      ...(old.verifiedUserOid === undefined ? {} : { verifiedUserOid: old.verifiedUserOid }),
    }, 'Replace', { etag: revision(old) }]);
    if (userOid && !targets.has(userOid)) actions.push(['create', {
      partitionKey: this.tenantId, rowKey: userOid, userOid, deleted: true, ...identityFromEntity(entity),
    }]);
    await this.transaction(this.routes, actions);
  }

  async resolveUserRoute(userOid: string, identity: RoutingIdentity | undefined, defaultInstanceId: string): Promise<UserRoute> {
    return this.assignVerifiedRoute(userOid, defaultInstanceId, 'auto', identity);
  }

  private async assignVerifiedRoute(userOid: string, instanceId: string, source: UserRoute['source'], identity?: RoutingIdentity): Promise<UserRoute> {
    userOid = normalizeRoutingUserOid(userOid);
    instanceId = normalizeRoutingInstanceId(instanceId);
    identity = identity && normalizeIdentity(identity);
    if (!identity) return this.assignRoute(userOid, instanceId, source);
    for (let attempt = 0; attempt < 5; attempt++) {
      const alias = await this.checkAlias(this.routes, userOid, identity);
      await this.checkAlias(this.bypass, userOid, identity);
      const current = await this.read(this.routes, userOid);
      const home = activeRoute(current) ? current : null;
      if (home) routeFromEntity(home);
      const pending = alias && manual(alias) && activeRoute(alias) ? routeRule(alias) : null;
      if (alias && !manual(alias) && home) {
        try {
          await this.enrich(this.routes, home, identity);
          const saved = await this.getRoute(userOid);
          if (saved) return saved;
          continue;
        } catch (error) {
          if (error instanceof RoutingStoreError && error.code === 'IDENTITY_UPDATE_CONFLICT') continue;
          throw error;
        }
      }
      const target = pending?.instanceId ?? (home ? String(home.instanceId) : instanceId);
      await this.requireInstance(target);
      const entity = {
        partitionKey: this.tenantId, rowKey: userOid, userOid, deleted: false,
        instanceId: target, createdAt: home?.createdAt ?? pending?.createdAt ?? new Date().toISOString(),
        source: pending ? 'admin' : home?.source ?? source,
        ...identity,
      };
      const actions: TransactionAction[] = [];
      if (!alias) actions.push(['create', this.alias(userOid, identity)]);
      else if (manual(alias)) actions.push(['update', this.alias(userOid, identity), 'Replace', { etag: revision(alias) }]);
      actions.push(current ? ['update', entity, 'Merge', { etag: revision(current) }] : ['create', entity]);
      try {
        await this.transaction(this.routes, actions);
        const saved = await this.getRoute(userOid);
        if (!saved) throw new RoutingConflictError();
        return saved;
      } catch (error) {
        if (!(error instanceof RoutingConflictError)) throw error;
      }
    }
    throw new RoutingConflictError();
  }

  async assignRoute(userOid: string, instanceId: string, source: UserRoute['source'], identity?: RoutingIdentity): Promise<UserRoute> {
    userOid = normalizeRoutingUserOid(userOid);
    instanceId = normalizeRoutingInstanceId(instanceId);
    if (source !== 'init' && source !== 'auto' && source !== 'admin') {
      throw new RoutingStoreError('Invalid route source.', 'INVALID_ROUTE_SOURCE', 400);
    }
    if (identity) return this.assignVerifiedRoute(userOid, instanceId, source, identity);
    const existing = await this.read(this.routes, userOid);
    if (activeRoute(existing)) return routeFromEntity(existing);
    await this.requireInstance(instanceId);
    const route: UserRoute = { userOid, instanceId, source, createdAt: new Date().toISOString() };
    try {
      const entity = {
        partitionKey: this.tenantId, rowKey: userOid,
        instanceId, source, createdAt: route.createdAt, deleted: false,
      };
      if (existing) await this.transaction(this.routes, [['update', entity, 'Merge', { etag: revision(existing) }]]);
      else await this.routes.createEntity(entity);
      const saved = await this.getRoute(userOid);
      if (!saved) throw new RoutingConflictError();
      return saved;
    } catch (error) {
      if (!(error instanceof RoutingConflictError) && !storageErrorIs(error, 409, ['EntityAlreadyExists'])) throw error;
      const winner = await this.getRoute(userOid);
      if (!winner && error instanceof RoutingConflictError) throw error;
      if (!winner) throw new RoutingStoreError('Concurrent route assignment winner is missing.', 'MISSING_ROUTE_WINNER');
      return winner;
    }
  }

  async listBypass(): Promise<string[]> {
    return (await this.listBypassUsers()).map(user => user.userOid);
  }

  async listBypassUsers(): Promise<({ userOid: string } & Partial<RoutingIdentity>)[]> {
    return (await this.listBypassRules()).filter(rule => rule.userOid !== undefined)
      .map(({ key: _, revision: __, ...rule }) => rule as { userOid: string } & Partial<RoutingIdentity>);
  }

  private async readBypass(key: string): Promise<Entity | null> {
    const current = await this.read(this.bypass, key);
    if (current) return current.deleted === true ? null : current;
    if (!key.startsWith('bypass:')) return null;
    const legacy = await this.read(this.config, key);
    if (!legacy) return null;
    bypassRule(legacy);
    // Insert-only compatibility copy. A removal tombstone wins over all old rows.
    const { etag, timestamp: _, ...fields } = legacy;
    try {
      await this.bypass.createEntity({ ...fields, partitionKey: this.tenantId, rowKey: key, legacyEtag: revision(legacy) });
    } catch (error) {
      if (!storageErrorIs(error, 409, ['EntityAlreadyExists'])) throw error;
    }
    const winner = await this.read(this.bypass, key);
    if (!winner) throw new RoutingConflictError();
    return winner.deleted === true ? null : winner;
  }

  async listBypassRules(): Promise<BypassRule[]> {
    const entities = new Map((await this.all(this.bypass)).map(entity => [String(entity.rowKey), entity]));
    for (const legacy of await this.list('bypass:')) {
      if (!entities.has(String(legacy.rowKey))) {
        const copied = await this.readBypass(String(legacy.rowKey));
        if (copied) entities.set(String(legacy.rowKey), copied);
      }
    }
    const rules: BypassRule[] = [];
    for (const entity of entities.values()) {
      if (entity.deleted === true) continue;
      if (String(entity.rowKey).startsWith('upn:') && !manual(entity)) {
        aliasOid(entity, normalizeRoutingUpn(entity.userUpn));
      } else rules.push(bypassRule(entity));
    }
    return rules;
  }

  async isBypassed(userOid: string, identity?: RoutingIdentity): Promise<boolean> {
    userOid = normalizeRoutingUserOid(userOid);
    identity = identity && normalizeIdentity(identity);
    for (let attempt = 0; attempt < 5; attempt++) {
      const home = await this.readBypass(`bypass:${userOid}`);
      if (home) bypassRule(home);
      if (!identity) return !!home;
      await this.checkAlias(this.routes, userOid, identity);
      const alias = await this.checkAlias(this.bypass, userOid, identity);
      const pending = alias && manual(alias) && alias.deleted !== true ? bypassRule(alias) : null;
      if (!pending && !home) return false;
      await this.claimIdentity(userOid, identity);
      if (alias && !manual(alias) && home) {
        try {
          await this.enrich(this.bypass, home, identity);
          return true;
        } catch (error) {
          if (error instanceof RoutingStoreError && error.code === 'IDENTITY_UPDATE_CONFLICT') continue;
          throw error;
        }
      }
      const current = home ?? await this.read(this.bypass, `bypass:${userOid}`);
      const entity = { partitionKey: this.tenantId, rowKey: `bypass:${userOid}`, userOid, ...identity, deleted: false };
      const actions: TransactionAction[] = [];
      if (!alias) actions.push(['create', this.alias(userOid, identity)]);
      else if (manual(alias)) actions.push(['update', this.alias(userOid, identity), 'Replace', { etag: revision(alias) }]);
      actions.push(current ? ['update', entity, 'Merge', { etag: revision(current) }] : ['create', entity]);
      try {
        await this.transaction(this.bypass, actions);
        return true;
      } catch (error) {
        if (!(error instanceof RoutingConflictError)) throw error;
      }
    }
    throw new RoutingConflictError();
  }

  async addBypassRule(input: AddBypassRuleInput): Promise<BypassRule> {
    const identity = normalizeIdentity(input);
    if (typeof input.displayName !== 'string') throw new RoutingStoreError('Display name is required.', 'INVALID_IDENTITY', 400);
    const routeAlias = await this.read(this.routes, upnKey(identity.userUpn));
    const bypassAlias = await this.read(this.bypass, upnKey(identity.userUpn));
    const bound = [routeAlias, bypassAlias].filter((alias): alias is Entity => !!alias && !manual(alias))
      .map(alias => aliasOid(alias, identity.userUpn));
    const userOid = input.userOid === undefined ? bound[0] : normalizeRoutingUserOid(input.userOid);
    if (bound.some(oid => oid !== userOid)) identityConflict();
    if (userOid && routeAlias?.verifiedUserOid !== undefined && routeAlias.verifiedUserOid !== userOid) identityConflict();
    if (userOid) {
      const route = await this.getRoute(userOid);
      if (route?.userUpn && route.userUpn !== identity.userUpn && !bound.includes(userOid)) identityConflict();
      if (bypassAlias && manual(bypassAlias) && bypassAlias.deleted !== true) throw new RoutingConflictError();
    }
    const key = userOid ? `bypass:${userOid}` : upnKey(identity.userUpn);
    const existing = await this.readBypass(key);
    if (existing) throw new RoutingConflictError();
    const tombstone = await this.read(this.bypass, key);
    const entity = { partitionKey: this.tenantId, rowKey: key, ...identity, ...(userOid ? { userOid } : {}), deleted: false };
    const actions: TransactionAction[] = [
      tombstone ? ['update', entity, 'Replace', { etag: revision(tombstone) }] : ['create', entity],
    ];
    if (userOid && !bypassAlias) actions.push(['create', this.alias(userOid, identity)]);
    await this.transaction(this.bypass, actions);
    return bypassRule((await this.read(this.bypass, key))!);
  }

  async addBypass(userOid: string, identity?: RoutingIdentity): Promise<void> {
    userOid = normalizeRoutingUserOid(userOid);
    if (identity) {
      identity = normalizeIdentity(identity);
      await this.checkAlias(this.routes, userOid, identity);
      await this.checkAlias(this.bypass, userOid, identity);
      if (await this.isBypassed(userOid, identity)) return;
      await this.addBypassRule({ userOid, ...identity, displayName: identity.displayName ?? '' });
      return;
    }
    if (await this.isBypassed(userOid)) return;
    const rowKey = `bypass:${userOid}`;
    const old = await this.read(this.bypass, rowKey);
    const entity = { partitionKey: this.tenantId, rowKey, userOid, deleted: false };
    try {
      if (old) await this.bypass.updateEntity(entity, 'Merge', { etag: revision(old) });
      else await this.bypass.createEntity(entity);
    } catch (error) {
      if (!contention(error)) throw error;
      if (!await this.isBypassed(userOid)) throw new RoutingConflictError();
    }
  }

  async removeBypassRule(key: string, expectedRevision?: string): Promise<void> {
    key = ruleKey(key, true);
    let entity = await this.readBypass(key);
    if (entity && key.startsWith('upn:') && !manual(entity)) {
      key = `bypass:${aliasOid(entity, normalizeRoutingUpn(entity.userUpn))}`;
      entity = await this.readBypass(key);
    }
    if (!entity) {
      if (expectedRevision !== undefined) throw new RoutingConflictError();
      return;
    }
    bypassRule(entity);
    if (expectedRevision !== undefined && (expectedRevision === '*' || expectedRevision !== revision(entity))) {
      throw new RoutingConflictError();
    }
    await this.transaction(this.bypass, [['update', {
      partitionKey: this.tenantId, rowKey: key, deleted: true,
    }, 'Merge', { etag: revision(entity) }]]);
  }

  async removeBypass(userOid: string): Promise<void> {
    await this.removeBypassRule(`bypass:${normalizeRoutingUserOid(userOid)}`);
  }

  async resolve(userOid: string): Promise<RoutingResolution> {
    const settings = await this.getSettings();
    if (!settings?.enabled) return { kind: 'disabled' };
    userOid = normalizeRoutingUserOid(userOid);
    if (await this.isBypassed(userOid)) return { kind: 'bypass' };
    const route = await this.getRoute(userOid)
      ?? await this.assignRoute(userOid, settings.defaultInstanceId, 'auto');
    return { kind: 'routed', route, target: await this.requireInstance(route.instanceId) };
  }

  async decide(userOid: string, currentInstanceId: string, publicBaseUrl: string): Promise<RoutingDecision> {
    const result = await this.resolve(userOid);
    if (result.kind !== 'routed') return result;
    currentInstanceId = normalizeRoutingInstanceId(currentInstanceId);
    const publicOrigin = normalizeRoutingBaseUrl(publicBaseUrl);
    const local = result.route.instanceId === currentInstanceId;
    if (local !== (result.target.baseUrl === publicOrigin)) {
      throw new RoutingStoreError('Logical instance ID and public origin disagree with the routing catalog.', 'INSTANCE_URL_MISMATCH');
    }
    return { ...result, kind: local ? 'local' : 'redirect' };
  }
}

class DisabledRoutingStore implements RoutingStore {
  async getSettings(): Promise<null> { return null; }
  async getSettingsRevision(): Promise<null> { return null; }
  async listInstances(): Promise<RoutingInstance[]> { return []; }
  async getInstance(): Promise<null> { return null; }
  async getRoute(): Promise<null> { return null; }
  async getRouteByUpn(): Promise<null> { return null; }
  async listRoutes(): Promise<UserRoute[]> { return []; }
  async listRouteRules(): Promise<RouteRule[]> { return []; }
  async getRouteRule(): Promise<null> { return null; }
  async listBypassRules(): Promise<BypassRule[]> { return []; }
  async listBypass(): Promise<string[]> { return []; }
  async listBypassUsers(): Promise<({ userOid: string } & Partial<RoutingIdentity>)[]> { return []; }
  async isBypassed(): Promise<boolean> { return false; }
  async resolve(): Promise<RoutingResolution> { return { kind: 'disabled' }; }
  async decide(): Promise<RoutingDecision> { return { kind: 'disabled' }; }
  private unsupported(): never {
    throw new RoutingStoreError('Routing administration requires the table backend.', 'ROUTING_UNSUPPORTED', 501);
  }
  async updateSettings(): Promise<RoutingSettings> { return this.unsupported(); }
  async assignRoute(): Promise<UserRoute> { return this.unsupported(); }
  async resolveUserRoute(): Promise<UserRoute> { return this.unsupported(); }
  async saveRouteRule(): Promise<RouteRule> { return this.unsupported(); }
  async deleteRouteRule(): Promise<void> { return this.unsupported(); }
  async addBypassRule(): Promise<BypassRule> { return this.unsupported(); }
  async removeBypassRule(): Promise<void> { return this.unsupported(); }
  async addBypass(): Promise<void> { return this.unsupported(); }
  async rememberIdentity(): Promise<void> { return this.unsupported(); }
  async removeBypass(): Promise<void> { return this.unsupported(); }
}

/** Construct clients only: table/config provisioning is an explicit operator step. */
export function createRoutingStore(cfg: { tenantId: string; endpoint?: string }): RoutingStore {
  if ((process.env.TWIN_REGISTRY_BACKEND ?? 'json').toLowerCase() !== 'table') return new DisabledRoutingStore();
  const endpoint = cfg.endpoint ?? process.env.TWIN_TABLE_ENDPOINT;
  if (!endpoint) throw new RoutingStoreError('TWIN_TABLE_ENDPOINT is required for routing.', 'MISSING_TABLE_ENDPOINT');
  const credential = new DefaultAzureCredential();
  return new TableRoutingStore(cfg.tenantId,
    new TableClient(endpoint, USER_ROUTES_TABLE_NAME, credential, networkTableOptions),
    new TableClient(endpoint, ROUTE_CONFIG_TABLE_NAME, credential, networkTableOptions),
    new TableClient(endpoint, USER_BYPASS_TABLE_NAME, credential, networkTableOptions));
}

export const openRoutingStore = createRoutingStore;
