// Copyright (c) Microsoft Corporation.
// Licensed under the MIT License.

// Bounded, insert-only alternative to the initial all-user bootstrap.
import { isDeepStrictEqual } from 'node:util';
import { isValidCreatorEntry } from '../dist/registry/settings.js';
import { decodeSetting } from '../dist/registry/setting-entity.js';
import {
  normalizeRoutingUserOid as oid, normalizeRoutingUpn as upn,
  normalizeRoutingInstanceId, normalizeRoutingBaseUrl, TableRoutingStore,
} from '../dist/portal/routing-store.js';

const upnKey = value => `upn:${encodeURIComponent(upn(value))}`;
const oidToken = value => `oid:${oid(value)}`;
const upnToken = value => upnKey(value);

async function list(client, partitionKey) {
  const result = [];
  for await (const row of client.listEntities({ queryOptions: { filter: `PartitionKey eq '${partitionKey}'` } })) {
    if (row.partitionKey !== partitionKey) throw new Error('Unexpected partition in backfill input');
    result.push(row);
  }
  return result.sort((a, b) => a.rowKey.localeCompare(b.rowKey));
}

async function snapshot({ legacy, routes, config }, options) {
  const creators = await legacy.getEntity('setting', 'allowed_creators');
  if (creators?.partitionKey !== 'setting' || creators.rowKey !== 'allowed_creators'
    || typeof creators.etag !== 'string' || !creators.etag.trim() || creators.etag === '*') {
    throw new Error('Creator setting with a usable ETag is required');
  }
  // These read-only store methods reuse the runtime settings/catalog validation.
  const store = new TableRoutingStore(options.tenantId, routes, config, undefined);
  const settings = await store.getSettings();
  const catalog = await store.getInstance('0');
  if (settings?.enabled !== true || settings.defaultInstanceId !== '0') {
    throw new Error('Creator backfill requires existing enabled/default-0 routing');
  }
  if (!catalog || catalog.baseUrl !== normalizeRoutingBaseUrl(options.instances.get('0'))) {
    throw new Error('Existing instance-0 catalog does not match the explicit target');
  }
  return {
    creators, settings, catalog,
    users: await list(legacy, 'user'),
    routes: await list(routes, options.tenantId),
  };
}

function plan(input, options) {
  const summary = {
    dryRun: !options.apply, creatorsOnly: true,
    creatorEtag: input.creators.etag, configRevision: input.settings.revision,
    rawEntries: 0, normalizedEntries: 0, duplicateEntries: 0, emails: 0, oids: 0,
    knownUsers: input.users.length, matchedKnownUsers: 0, distinctCandidates: 0,
    deduplicatedCandidates: 0, preassignable: 0, pending: 0, oidOnly: 0,
    same0: 0, excluded: 0, tombstones: 0, preservedBindings: 0,
    planned: 0, plannedRows: 0, inserted: 0, insertedRows: 0, conflicts: [],
  };
  const raw = Object.hasOwn(input.creators, 'formatVersion')
    ? decodeSetting(input.creators, 'allowed_creators')
    : JSON.parse(input.creators.value);
  if (!Array.isArray(raw) || !raw.length) throw new Error('Creator allowlist must be a nonempty JSON array');
  const entries = new Set();
  for (const entry of raw) {
    if (typeof entry !== 'string' || !isValidCreatorEntry(entry) || entry.includes('*')) {
      throw new Error('Creator allowlist contains an invalid or wildcard entry');
    }
    entries.add(entry.includes('@') ? upn(entry) : oid(entry));
  }
  summary.rawEntries = raw.length;
  summary.normalizedEntries = entries.size;
  summary.duplicateEntries = raw.length - entries.size;
  const users = new Map();
  const emails = new Map();
  for (const row of input.users) {
    const userOid = oid(row.oid ?? row.rowKey);
    if (oid(row.rowKey) !== userOid || users.has(userOid)) {
      throw new Error('Duplicate or inconsistent local user OID binding');
    }
    const userUpn = row.upn == null || ['', 'unknown'].includes(String(row.upn).trim().toLowerCase())
      ? undefined : upn(row.upn);
    if (userUpn && emails.has(userUpn)) throw new Error('Ambiguous local email binding');
    const identity = { userOid, userUpn };
    users.set(userOid, identity);
    if (userUpn) emails.set(userUpn, identity);
  }
  const candidates = new Map();
  for (const entry of entries) {
    const email = entry.includes('@');
    summary[email ? 'emails' : 'oids']++;
    const identity = email ? emails.get(entry) ?? { userUpn: entry }
      : users.get(entry) ?? { userOid: entry };
    candidates.set(identity.userOid ?? upnKey(identity.userUpn), identity);
  }
  summary.distinctCandidates = candidates.size;
  summary.deduplicatedCandidates = entries.size - candidates.size;

  // Index ALL secondary references, including old UPNs and deleted bindings.
  // Local rows are identity links only; they never add candidates.
  const index = new Map();
  const add = (tokens, row) => {
    const link = { tokens, row };
    for (const token of tokens) {
      if (!index.has(token)) index.set(token, []);
      index.get(token).push(link);
    }
  };
  for (const user of users.values()) {
    add([oidToken(user.userOid), ...(user.userUpn ? [upnToken(user.userUpn)] : [])]);
  }
  const routeKeys = new Set();
  for (const row of input.routes) {
    if (routeKeys.has(row.rowKey)) throw new Error('Duplicate routing row key');
    routeKeys.add(row.rowKey);
    const emailKey = row.rowKey.startsWith('upn:');
    const keyToken = emailKey ? upnToken(decodeURIComponent(row.rowKey.slice(4))) : oidToken(row.rowKey);
    if ((emailKey ? keyToken : oid(row.rowKey)) !== row.rowKey) throw new Error('Noncanonical routing key');
    const tokens = new Set([keyToken]);
    if (row.userUpn !== undefined) tokens.add(upnToken(row.userUpn));
    if (row.userOid !== undefined) tokens.add(oidToken(row.userOid));
    if (row.verifiedUserOid !== undefined) tokens.add(oidToken(row.verifiedUserOid));
    if (row.instanceId !== undefined) normalizeRoutingInstanceId(row.instanceId);
    if (emailKey && (row.userUpn === undefined || upnKey(row.userUpn) !== row.rowKey)) {
      throw new Error('Routing UPN key mismatch');
    }
    add([...tokens], row);
  }
  const excluded = new Set((options.excludeUserOids ?? []).map(oid));
  const planned = [];
  const createdAt = new Date().toISOString();
  for (const candidate of candidates.values()) {
    const { userOid, userUpn } = candidate;
    if (userOid && users.has(userOid)) summary.matchedKnownUsers++;
    const tokens = new Set([
      ...(userOid ? [oidToken(userOid)] : []), ...(userUpn ? [upnToken(userUpn)] : []),
    ]);
    const related = new Set();
    for (const token of tokens) {
      for (const link of index.get(token) ?? []) {
        if (link.row) related.add(link.row);
        for (const linked of link.tokens) tokens.add(linked);
      }
    }
    const boundOids = [...tokens].filter(token => token.startsWith('oid:')).map(token => token.slice(4));
    if (boundOids.length > 1) {
      summary.conflicts.push({ reason: 'Ambiguous routing identity binding' });
      continue;
    }
    if (boundOids.some(value => excluded.has(value))) { summary.excluded++; continue; }
    const existing = [...related];
    const nonzero = existing.filter(row => row.deleted !== true && row.instanceId !== undefined && row.instanceId !== '0');
    if (nonzero.length) {
      summary.conflicts.push({ reason: 'Existing nonzero creator destination', rowKeys: nonzero.map(row => row.rowKey) });
      continue;
    }
    if (existing.some(row => row.deleted === true)) { summary.tombstones++; continue; }
    if (existing.some(row => row.instanceId === '0')) { summary.same0++; continue; }
    if (existing.length) { summary.preservedBindings++; continue; }
    const identity = userUpn ? { userUpn } : {};
    const entities = [{
      partitionKey: options.tenantId, rowKey: userOid ?? upnKey(userUpn),
      instanceId: '0', source: 'init', createdAt, ...identity,
    }];
    if (userOid && userUpn) {
      entities.push({ partitionKey: options.tenantId, rowKey: upnKey(userUpn), userOid, userUpn });
    }
    summary[userOid ? 'preassignable' : 'pending']++;
    if (userOid && !userUpn) summary.oidOnly++;
    planned.push(entities);
  }
  summary.planned = planned.length;
  summary.plannedRows = planned.reduce((count, entities) => count + entities.length, 0);
  return { summary, planned };
}

export async function prepareCreatorRouting(clients, options) {
  if (options.instanceId !== '0' || options.catalogOnly || !options.instances.has('0')) {
    throw new Error('Creator backfill requires instance 0 and its known catalog, not catalog-only');
  }
  const input = await snapshot(clients, options);
  const { summary, planned } = plan(input, options);
  if (!options.apply || summary.conflicts.length || !planned.length) return summary;
  const latest = await snapshot(clients, options);
  if (!isDeepStrictEqual(input, latest)) {
    summary.conflicts.push({ reason: 'Creator input, local identities, routing, or config changed; rerun dry-run' });
    return summary;
  }
  for (const entities of planned) {
    try {
      // Atomic compare-against-absence for the canonical row AND its UPN alias.
      // Even a single manual/OID-only rule uses this insert-only transaction.
      await clients.routes.submitTransaction(entities.map(entity => ['create', entity]));
      summary.inserted++;
      summary.insertedRows += entities.length;
    } catch (error) {
      if (error.statusCode === 409 || error.statusCode === 412) {
        summary.conflicts.push({ reason: 'Concurrent route insert; remaining inserts aborted, no overwrite or rollback' });
        break;
      }
      // Preserve partial progress on transport/auth failures without claiming success.
      error.backfillSummary = summary;
      error.message = `${error.message} (creator backfill: ${summary.inserted} confirmed inserts, ${summary.insertedRows} rows; failed transaction outcome may be unknown; rerun dry-run)`;
      throw error;
    }
  }
  return summary;
}
