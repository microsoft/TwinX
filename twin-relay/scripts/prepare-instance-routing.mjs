// Copyright (c) Microsoft Corporation.
// Licensed under the MIT License.

// Offline tests import prepareRouting with fake clients. Only main authenticates.
import { parseArgs } from 'node:util';
import { pathToFileURL } from 'node:url';
import { AzureCliCredential } from '@azure/identity';
import { TableClient, TableServiceClient } from '@azure/data-tables';
import { instanceTableName } from '../dist/shared/instance-config.js';
import { prepareCreatorRouting } from './prepare-creator-routing.mjs';
import {
  normalizeRoutingInstanceId,
  normalizeRoutingUserOid as oid,
  normalizeRoutingUpn,
  normalizeRoutingBaseUrl as httpsOrigin,
  USER_ROUTES_TABLE_NAME,
  ROUTE_CONFIG_TABLE_NAME,
  USER_BYPASS_TABLE_NAME,
} from '../dist/portal/routing-store.js';

export function parsePreparationArgs(args) {
  const { values } = parseArgs({
    args,
    options: {
      'table-endpoint': { type: 'string' },
      'tenant-id': { type: 'string' },
      'instance-id': { type: 'string' },
      'base-url': { type: 'string' },
      'admin-oid': { type: 'string' },
      'legacy-table': { type: 'string' },
      'known-instance': { type: 'string', multiple: true, default: [] },
      'dry-run': { type: 'boolean', default: false },
      'catalog-only': { type: 'boolean', default: false },
      'isolated-catalog': { type: 'boolean', default: false },
      'creators-only': { type: 'boolean', default: false },
      'exclude-user-oid': { type: 'string', multiple: true, default: [] },
      apply: { type: 'boolean', default: false },
    },
  });
  for (const key of ['table-endpoint', 'tenant-id', 'instance-id', 'base-url', 'admin-oid', 'legacy-table']) {
    if (!values[key]) throw new Error(`--${key} is required (no target defaults)`);
  }
  if (values.apply && values['dry-run']) throw new Error('--apply and --dry-run are mutually exclusive');
  const instanceId = normalizeRoutingInstanceId(values['instance-id']);
  if (values['creators-only'] && (values['catalog-only'] || instanceId !== '0')) {
    throw new Error('--creators-only requires --instance-id 0 and excludes --catalog-only');
  }
  if (values['isolated-catalog'] && !values['catalog-only']) {
    throw new Error('--isolated-catalog requires --catalog-only');
  }
  if (values['exclude-user-oid'].length && !values['creators-only']) {
    throw new Error('--exclude-user-oid requires --creators-only');
  }
  const instances = new Map();
  const addInstance = (id, url) => {
    if (!id) throw new Error('Known instance ID is required');
    id = normalizeRoutingInstanceId(id);
    // Check the longest fixed table name before any network call.
    instanceTableName('conversationrefs', { TWIN_INSTANCE_ID: id });
    const baseUrl = httpsOrigin(url);
    if (instances.has(id) && instances.get(id) !== baseUrl) throw new Error(`Conflicting URLs for instance ${id}`);
    if ([...instances].some(([otherId, otherUrl]) => otherId !== id && otherUrl === baseUrl)) {
      throw new Error('Different instances must not share one portal origin');
    }
    instances.set(id, baseUrl);
  };
  addInstance(instanceId, values['base-url']);
  for (const entry of values['known-instance']) {
    const separator = entry.indexOf('=');
    if (separator < 1) throw new Error('--known-instance must be ID=https://host');
    addInstance(entry.slice(0, separator), entry.slice(separator + 1));
  }
  if (!values['isolated-catalog'] && !instances.has('0')) {
    throw new Error('Supply instance 0 in --known-instance for the legacy/default catalog');
  }
  if (values['isolated-catalog'] && instances.size !== 1) {
    throw new Error('--isolated-catalog accepts only the selected instance');
  }
  instanceTableName(values['legacy-table'], { TWIN_INSTANCE_ID: instanceId });
  return {
    endpoint: httpsOrigin(values['table-endpoint']),
    tenantId: oid(values['tenant-id']),
    adminOid: oid(values['admin-oid']),
    instanceId,
    legacyTable: instanceTableName(values['legacy-table'], { TWIN_INSTANCE_ID: '0' }),
    instances,
    apply: values.apply,
    catalogOnly: values['catalog-only'],
    isolatedCatalog: values['isolated-catalog'],
    creatorsOnly: values['creators-only'],
    excludeUserOids: values['exclude-user-oid'].map(oid),
  };
}

async function rows(client, filter, allowMissing = false) {
  try {
    const result = [];
    for await (const row of client.listEntities({ queryOptions: { filter } })) result.push(row);
    return result;
  } catch (error) {
    if (allowMissing && error.statusCode === 404) return [];
    throw error;
  }
}

async function catalogRows(config, tenantId, instances) {
  const result = [];
  for (const key of ['settings', ...[...instances.keys()].map(id => `instance:${id}`)]) {
    try {
      const row = await config.getEntity(tenantId, key);
      if (row) result.push(row);
    } catch (error) {
      if (error.statusCode !== 404) throw error;
    }
  }
  return result;
}

function sameFields(actual, expected) {
  return Object.entries(expected).every(([key, value]) => key === 'createdAt' || actual[key] === value);
}

/**
 * Rollout: freeze old routing-admin writes, run prep, replace every old relay,
 * then resume admin writes. Old relays still read routeconfig bypass rows;
 * they cannot observe new userbypass rules or removals. Prep never deletes them.
 * Keep the freeze through rollback to old binaries as well.
 */
export async function prepareRouting({ legacy, routes, config, bypass, service }, options) {
  if (options.creatorsOnly) return prepareCreatorRouting({ legacy, routes, config }, options);
  const { tenantId, instances, apply } = options;
  const summary = {
    dryRun: !apply, catalogOnly: !!options.catalogOnly, legacyUsers: 0, uniqueUsers: 0,
    duplicates: 0, invalid: 0, planned: 0, inserted: 0, enriched: 0, existing: 0, conflicts: [],
  };
  summary.tables = [
    ...[options.legacyTable, 'adminsettings', 'conversationrefs'].map(base =>
      instanceTableName(base, { TWIN_INSTANCE_ID: options.instanceId })),
    ...(options.catalogOnly && options.instanceId !== '0' ? [options.legacyTable] : []),
    USER_ROUTES_TABLE_NAME, ROUTE_CONFIG_TABLE_NAME, USER_BYPASS_TABLE_NAME,
  ];
  const users = new Set();
  const identities = new Map();
  const upnOwners = new Map();
  for (const row of options.catalogOnly ? [] : await rows(legacy, "PartitionKey eq 'user'")) {
    summary.legacyUsers++;
    let userOid;
    try {
      userOid = oid(row.oid ?? row.rowKey);
      if (oid(row.rowKey) !== userOid) throw new Error('user key mismatch');
    } catch {
      summary.invalid++;
      summary.conflicts.push({ table: options.legacyTable, rowKey: row.rowKey, reason: 'invalid user identity' });
      continue;
    }
    if (users.has(userOid)) summary.duplicates++;
    users.add(userOid);
    if (row.upn != null
      && !(typeof row.upn === 'string' && ['', 'unknown'].includes(row.upn.trim().toLowerCase()))) {
      try {
        const userUpn = normalizeRoutingUpn(row.upn);
        if (row.name !== undefined && typeof row.name !== 'string') throw new Error('invalid display name');
        const identity = { userUpn, ...(row.name?.trim() ? { displayName: row.name.trim() } : {}) };
        if ((upnOwners.has(userUpn) && upnOwners.get(userUpn) !== userOid)
          || (identities.has(userOid) && !sameFields(identities.get(userOid), identity))) {
          throw new Error('ambiguous user identity');
        }
        identities.set(userOid, identity);
        upnOwners.set(userUpn, userOid);
      } catch {
        summary.invalid++;
        summary.conflicts.push({ table: options.legacyTable, rowKey: row.rowKey, reason: 'invalid or ambiguous user identity' });
      }
    }
  }
  summary.uniqueUsers = users.size;
  const filter = `PartitionKey eq '${tenantId}'`;
  const currentRoutes = new Map((options.catalogOnly ? [] : await rows(routes, filter, true)).map(row => [row.rowKey, row]));
  const deletedUsers = new Set([...currentRoutes.values()].filter(row => row.deleted === true)
    .map(row => row.verifiedUserOid ?? row.rowKey));
  const currentConfig = new Map((options.catalogOnly
    ? await catalogRows(config, tenantId, instances)
    : await rows(config, filter, true)).map(row => [row.rowKey, row]));
  const currentBypass = new Map((options.catalogOnly ? [] : await rows(bypass, filter, true)).map(row => [row.rowKey, row]));
  const settings = currentConfig.get('settings');
  // Do not disguise existing routing state as a fresh disabled deployment.
  summary.settings = settings
    ? { enabled: settings.enabled, defaultInstanceId: settings.defaultInstanceId, etag: settings.etag }
    : { enabled: false, defaultInstanceId: options.isolatedCatalog ? options.instanceId : '0' };
  const planned = [];
  const plan = (table, client, existing, entity) => {
    const current = existing.get(entity.rowKey);
    if (!current) planned.push({ table, client, entity });
    else if (sameFields(current, entity)) summary.existing++;
    else summary.conflicts.push({ table, rowKey: entity.rowKey, reason: 'existing value differs; not overwritten' });
  };
  const enrich = (table, client, current, identity) => {
    if (!identity || sameFields(current, identity)) return;
    if (typeof current.etag !== 'string' || !current.etag || current.etag === '*') {
      summary.conflicts.push({ table, rowKey: current.rowKey, reason: 'identity update requires an ETag' });
      return;
    }
    planned.push({
      table, client, etag: current.etag,
      entity: { partitionKey: tenantId, rowKey: current.rowKey, ...identity },
    });
  };
  if (!settings) {
    plan('routeconfig', config, currentConfig, {
      partitionKey: tenantId, rowKey: 'settings', enabled: false,
      defaultInstanceId: options.isolatedCatalog ? options.instanceId : '0',
    });
  } else {
    summary.existing++;
  }
  for (const [instanceId, baseUrl] of instances) {
    plan('routeconfig', config, currentConfig, {
      partitionKey: tenantId, rowKey: `instance:${instanceId}`, instanceId, baseUrl,
    });
  }
  for (const old of currentConfig.values()) {
    if (!old.rowKey.startsWith('bypass:')) continue;
    let userOid;
    try {
      userOid = oid(old.userOid);
      if (old.rowKey !== `bypass:${userOid}` || old.userOid !== userOid) throw new Error('key mismatch');
      if (old.userUpn !== undefined && normalizeRoutingUpn(old.userUpn) !== old.userUpn) throw new Error('UPN mismatch');
      if (old.displayName !== undefined && (typeof old.displayName !== 'string' || old.userUpn === undefined)) throw new Error('invalid display name');
      if (typeof old.etag !== 'string' || !old.etag || old.etag === '*') throw new Error('missing ETag');
    } catch {
      summary.conflicts.push({ table: 'routeconfig', rowKey: old.rowKey, reason: 'invalid legacy bypass identity or ETag' });
      continue;
    }
    // Existing dedicated rows, especially removal tombstones, are authoritative.
    if (currentBypass.has(old.rowKey)) { summary.existing++; continue; }
    const { etag, timestamp, ...fields } = old;
    planned.push({
      table: USER_BYPASS_TABLE_NAME, client: bypass, legacyEtag: etag,
      entity: { ...fields, ...identities.get(userOid), legacyEtag: etag },
    });
  }
  const createdAt = new Date().toISOString();
  for (const userOid of users) {
    const existing = currentRoutes.get(userOid);
    if (deletedUsers.has(userOid)) { summary.existing++; continue; }
    const identity = identities.get(userOid);
    if (identity) {
      const aliasKey = `upn:${encodeURIComponent(identity.userUpn)}`;
      const alias = currentRoutes.get(aliasKey);
      if (alias?.deleted === true) { summary.existing++; continue; }
      if (alias?.instanceId !== undefined && alias.userOid === undefined) {
        // An admin email rule is consumed by verified login, not legacy backfill.
        summary.existing++;
        continue;
      } else if (alias?.instanceId !== undefined) {
        summary.conflicts.push({ table: 'userroutes', rowKey: aliasKey, reason: 'alias must not contain a destination' });
      } else {
        plan('userroutes', routes, currentRoutes, {
          partitionKey: tenantId, rowKey: aliasKey, userOid, userUpn: identity.userUpn,
        });
      }
    }
    if (existing?.userOid !== undefined && existing.userOid !== userOid) {
      summary.conflicts.push({ table: 'userroutes', rowKey: userOid, reason: 'canonical identity mismatch' });
      continue;
    }
    if (existing) {
      try { normalizeRoutingInstanceId(existing.instanceId); }
      catch {
        summary.conflicts.push({ table: 'userroutes', rowKey: userOid, reason: 'invalid existing destination' });
        continue;
      }
      summary.existing++;
      enrich('userroutes', routes, existing, identity);
      continue;
    }
    plan('userroutes', routes, currentRoutes, {
      partitionKey: tenantId, rowKey: userOid, instanceId: '0', createdAt, source: 'init', ...identity,
    });
  }
  summary.planned = planned.length;
  // Validate the whole plan first. Conflicts require review, not a partial bootstrap.
  if (!apply || summary.conflicts.length) return summary;
  for (const table of new Set(summary.tables)) {
    try {
      await service.createTable(table);
    } catch (error) {
      if (error.code !== 'TableAlreadyExists' && error.details?.errorCode !== 'TableAlreadyExists') throw error;
    }
  }
  for (const { table, client, entity, etag, legacyEtag } of planned) {
    if (table === 'userroutes' && deletedUsers.has(entity.rowKey)) continue;
    try {
      if (legacyEtag && (await config.getEntity(tenantId, entity.rowKey)).etag !== legacyEtag) {
        summary.conflicts.push({ table: 'routeconfig', rowKey: entity.rowKey, reason: 'legacy bypass changed concurrently; rerun preparation' });
        break;
      }
      if (etag) {
        await client.updateEntity(entity, 'Merge', { etag });
        summary.enriched++;
        continue;
      }
      // createEntity is a compare-against-absence write, never an unconditional
      // upsert. Existing config ETags remain untouched (updates belong to the API).
      await client.createEntity(entity);
      summary.inserted++;
    } catch (error) {
      if (etag && (error.statusCode === 412 || error.statusCode === 404)) {
        summary.conflicts.push({ table, rowKey: entity.rowKey, reason: 'identity changed concurrently; not overwritten' });
        break;
      }
      if (error.statusCode !== 409) throw error;
      const current = await client.getEntity(entity.partitionKey, entity.rowKey);
      if (table === USER_BYPASS_TABLE_NAME) {
        // The dedicated table wins, including a concurrent removal tombstone.
        summary.existing++;
        continue;
      }
      const validIdentity = table !== 'userroutes' || (entity.rowKey.startsWith('upn:')
        ? current.instanceId === undefined : current.userOid === undefined || current.userOid === entity.rowKey);
      if (table === 'userroutes' && current.deleted === true) {
        if (entity.rowKey.startsWith('upn:')) deletedUsers.add(entity.userOid);
        summary.existing++;
        continue;
      }
      if (sameFields(current, entity) && validIdentity) summary.existing++;
      else if (table === 'userroutes' && !entity.rowKey.startsWith('upn:')
        && typeof current.instanceId === 'string' && /^(0|[1-9]\d*)$/.test(current.instanceId)
        && (current.userOid === undefined || current.userOid === entity.rowKey)) summary.existing++;
      else {
        summary.conflicts.push({ table, rowKey: entity.rowKey, reason: 'concurrent insert differs; not overwritten' });
        break;
      }
    }
  }
  return summary;
}

async function main() {
  const options = parsePreparationArgs(process.argv.slice(2));
  const credential = new AzureCliCredential({ tenantId: options.tenantId });
  const token = await credential.getToken('https://storage.azure.com/.default');
  const claims = JSON.parse(Buffer.from(token.token.split('.')[1], 'base64url').toString());
  if (oid(claims.tid) !== options.tenantId || oid(claims.oid) !== options.adminOid) {
    throw new Error('The az login identity does not match the explicit tenant/admin operator');
  }
  const client = table => new TableClient(options.endpoint, table, credential);
  const summary = await prepareRouting({
    legacy: options.catalogOnly ? undefined : client(options.legacyTable),
    routes: client(USER_ROUTES_TABLE_NAME), config: client(ROUTE_CONFIG_TABLE_NAME),
    bypass: client(USER_BYPASS_TABLE_NAME),
    service: new TableServiceClient(options.endpoint, credential),
  }, options);
  process.stdout.write(`${JSON.stringify({ endpoint: options.endpoint, tenantId: options.tenantId, instanceId: options.instanceId, ...summary }, null, 2)}\n`);
  if (summary.conflicts.length) process.exitCode = 2;
}

if (process.argv[1] && import.meta.url === pathToFileURL(process.argv[1]).href) {
  main().catch(error => {
    process.stderr.write(`${error.stack ?? error}\n`);
    process.exitCode = 1;
  });
}
