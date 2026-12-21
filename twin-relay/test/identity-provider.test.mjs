// Copyright (c) Microsoft Corporation.
// Licensed under the MIT License.

import { test } from 'node:test';
import assert from 'node:assert/strict';
import { mkdtemp, rm } from 'node:fs/promises';
import { join } from 'node:path';
import { randomUUID } from 'node:crypto';
import { CloudAdapter, MsalTokenProvider } from '@microsoft/agents-hosting';
import { Activity } from '@microsoft/agents-activity';
import { ManagedIdentityCredential } from '@azure/identity';
import { configureIdentityProvider } from '../dist/relay/identity-provider.js';
import { IdentityStore, validateCatalog, identityStoreScope, openIdentityStore } from '../dist/identity/store.js';
import { IdentityManager } from '../dist/identity/manager.js';
import { parseAzureResourceId, SITE_RESOURCE_TYPE, UAMI_RESOURCE_TYPE, BOT_RESOURCE_TYPE, azureResourceId } from '../dist/shared/azure-resource-id.js';
import { TableClient } from '@azure/data-tables';

const botAppId = '00000000-0000-4000-8000-000000000101';
const secondBot = 'aaaaaaaa-aaaa-4aaa-8aaa-aaaaaaaaaaaa';
const tenantId = '11111111-1111-4111-8111-111111111111';
const cfg = { azureSubscriptionId: 'subscription', azureResourceGroup: 'rg', azureRegion: 'eastus2' };
const p = id => ({ id, url: `https://${id}.azurewebsites.net`, audience: secondBot,
  resourceId: `/subscriptions/subscription/resourceGroups/rg-${id}/providers/Microsoft.Web/sites/${id}`, enabled: true, maxIdentities: 10 });

async function fixture(t) {
  const dir = await mkdtemp(join(process.cwd(), '.twin-identity-'));
  t.after(() => rm(dir, { recursive: true, force: true }));
  const store = new IdentityStore(undefined, join(dir, 'identity.json'));
  await store.init();
  const calls = [];
  const azure = {
    providerPlacement: async id => ({ resourceGroup: id ? parseAzureResourceId(id, SITE_RESOURCE_TYPE).resourceGroup : cfg.azureResourceGroup, location: 'eastus2' }),
    resourceGroupUsage: async () => ({ uamiIds: [], botIds: [] }),
    createUami: async (name, placement) => {
      calls.push({ createUami: name, placement });
      return { id: azureResourceId(cfg.azureSubscriptionId, placement.resourceGroup, UAMI_RESOURCE_TYPE, name), name, clientId: botAppId, principalId: 'principal' };
    },
    botResourceId: (name, rg) => azureResourceId(cfg.azureSubscriptionId, rg, BOT_RESOURCE_TYPE, name),
    identityAssignments: async () => [],
    setIdentityBinding: async (uami, attached, site) => { calls.push({ uami, attached, site: site ?? 'local' }); },
    probeConnectorIdentity: async () => { calls.push({ probe: 'local' }); },
    refreshUamiActivity: async id => ({ ok: true, clientId: id }),
  };
  const bot = { botAppId, uamiResourceId: '/identity/test', azureBotResourceId: '/bot/test', provisioningMode: 'auto', status: 'active' };
  const repo = { getByBotAppId: id => id === botAppId ? bot : null, reload: async () => {} };
  const manager = new IdentityManager(store, cfg, azure, repo);
  t.mock.method(ManagedIdentityCredential.prototype, 'getToken', async () => ({ token: 'caller-token', expiresOnTimestamp: Date.now() + 3600000 }));
  const remote = [];
  t.mock.method(globalThis, 'fetch', async (url, options) => {
    const body = JSON.parse(options.body);
    remote.push({ url, ...body });
    return Response.json({ providerId: body.providerId, botAppId: body.botAppId, accessToken: `remote-${body.providerId}`, expiresOnTimestamp: Date.now() + 3600000 });
  });
  const migrate = async (action, target) => { manager.startMigration(botAppId, action, target); await manager.running.get(botAppId); return (await store.binding(botAppId, true)).value; };
  return { store, manager, calls, azure, bot, migrate, remote, repo };
}

test('catalog revisions preserve routing and warning thresholds do not block creation', async t => {
  const { store, manager } = await fixture(t);
  await manager.saveCatalog({ providers: [p('group-a')], defaultProviderId: 'group-a' }, 'new');
  await assert.rejects(manager.saveCatalog({ providers: [], defaultProviderId: null }, 'new'), /changed/);
  assert.equal(await manager.resolve(botAppId), null); // default affects new bots, not existing ones.
  await manager.provision(botAppId, '/identity/test');
  assert.equal((await manager.resolve(botAppId)).id, 'group-a');
  const state = await store.catalog();
  await manager.saveCatalog({ providers: [{ ...p('group-a'), maxIdentities: 1 }], defaultProviderId: 'group-a' }, state.revision);
  await manager.provision(secondBot, '/identity/second');
  assert.equal((await manager.resolve(secondBot)).id, 'group-a');
  assert.throws(() => validateCatalog({ providers: [{ ...p('group-a'), url: 'https://evil.example' }], defaultProviderId: null }, cfg), /HTTPS origin/);
  await assert.rejects(manager.saveCatalog({ providers: [], defaultProviderId: null }, (await store.catalog()).revision), /referenced/);
});

test('existing SDK adapters observe local/remote cutover and rollback without restart', async t => {
  const { manager, store, migrate, remote } = await fixture(t);
  t.mock.method(MsalTokenProvider.prototype, 'getAccessToken', async () => 'local-token');
  const adapter = new CloudAdapter({ tenantId, clientId: botAppId });
  configureIdentityProvider(adapter, { tenantId, clientId: botAppId }, manager.resolve);
  const provider = adapter.connectionManager.getDefaultConnection();
  assert.equal(await provider.getAccessToken('https://api.botframework.com'), 'local-token');
  await manager.saveCatalog({ providers: [p('group-a')], defaultProviderId: null }, 'new');
  assert.equal((await migrate('prepare', 'group-a')).providerId, null);
  assert.equal((await migrate('commit')).providerId, 'group-a');
  const activity = Activity.fromObject({ type: 'message', serviceUrl: 'https://smba.trafficmanager.net/teams/' });
  assert.ok(await adapter.createConnectorClientWithIdentity({ aud: botAppId }, activity));
  const before = remote.length;
  assert.equal(await provider.getAccessToken('https://api.botframework.com/.default'), 'remote-group-a');
  assert.equal(remote.length, before);
  await migrate('rollback');
  assert.equal(await provider.getAccessToken('https://api.botframework.com'), 'local-token');
  assert.equal((await store.binding(botAppId)).value.migration.phase, 'rolledBack');
});

test('migration checkpoints resume after failure; finish detaches only after switch; rollback reattaches before routing', async t => {
  const { manager, store, migrate, azure, calls } = await fixture(t);
  await manager.saveCatalog({ providers: [p('group-a')], defaultProviderId: null }, 'new');
  const original = azure.setIdentityBinding;
  azure.setIdentityBinding = async () => { throw new Error('ARM not ready'); };
  let b = await migrate('prepare', 'group-a');
  assert.equal(b.providerId, null);
  assert.equal(b.migration.phase, 'preparing');
  assert.match(b.lastError, /ARM not ready/);
  azure.setIdentityBinding = original;
  await migrate('prepare', 'group-a');
  await migrate('commit');
  assert.equal(calls.some(c => c.attached === false), false);
  b = await migrate('finish');
  assert.equal(b.providerId, 'group-a');
  assert.equal(b.migration.phase, 'finished');
  assert.equal(calls.at(-1).site, 'local');
  assert.equal(calls.at(-1).attached, false);
  azure.probeConnectorIdentity = async () => { throw new Error('source not ready'); };
  b = await migrate('rollback');
  assert.equal(b.providerId, 'group-a');
  azure.probeConnectorIdentity = async () => {};
  b = await migrate('rollback');
  assert.equal(b.providerId, null);
  assert.equal(b.migration.phase, 'rolledBack');
  assert.equal((await store.catalog()).value.defaultProviderId, null);
});

test('deprovision cannot delete a UAMI after an unconfirmed detach; refresh goes to assigned provider', async t => {
  const { manager, azure, bot, remote } = await fixture(t);
  await manager.saveCatalog({ providers: [p('group-a')], defaultProviderId: 'group-a' }, 'new');
  await manager.provision(botAppId, bot.uamiResourceId);
  assert.equal((await manager.refresh(botAppId)).ok, true);
  assert.ok(remote.at(-1).url.endsWith('/v1/activity'));
  let deleted = false;
  azure.setIdentityBinding = async () => { throw new Error('detach unconfirmed'); };
  await assert.rejects(manager.deprovision(bot, async () => { deleted = true; }), /unconfirmed/);
  assert.equal(deleted, false);
});

test('failed store writes preserve cached state and failed reads do not become local fallback', async t => {
  const { manager, store } = await fixture(t);
  await manager.saveCatalog({ providers: [p('group-a')], defaultProviderId: 'group-a' }, 'new');
  await manager.provision(botAppId, '/identity/test');
  const table = { getEntity: async () => { throw Object.assign(new Error('unavailable'), { statusCode: 503 }); }, createTable: async () => {} };
  const failed = new IdentityManager(new IdentityStore(table), cfg, {}, {});
  await assert.rejects(failed.resolve(botAppId), /unavailable/);
  await assert.rejects(store.saveCatalog({ providers: [], defaultProviderId: null }, 'stale'), /changed/);
  assert.equal((await store.catalog()).value.providers[0].id, 'group-a');
  table.getEntity = async () => { throw Object.assign(new Error('table missing'), { statusCode: 404, code: 'TableNotFound' }); };
  await assert.rejects(failed.resolve(botAppId), /table missing/);
});

test('advisory thresholds do not query Azure or reject concurrent reservations', async t => {
  const { manager, azure } = await fixture(t);
  await manager.saveCatalog({ providers: [{ ...p('group-a'), maxIdentities: 1 }], defaultProviderId: 'group-a' }, 'new');
  azure.identityAssignments = async () => assert.fail('Warnings must not query Azure');
  const results = await Promise.allSettled([manager.provision(botAppId, '/identity/test'), manager.provision(secondBot, '/identity/second')]);
  assert.deepEqual(results.map(r => r.status), ['fulfilled', 'fulfilled']);
});

test('Azure Table nested OData missing-row code is empty state, not storage failure', async () => {
  const table = {
    getEntity: async () => { throw Object.assign(new Error('missing row'), { statusCode: 404, details: { odataError: { code: 'ResourceNotFound' } } }); },
  };
  const store = new IdentityStore(table);
  assert.equal((await store.catalog()).revision, 'new');
  assert.equal(await store.binding(botAppId), null);
  table.getEntity = async () => { throw Object.assign(new Error('missing table'), { statusCode: 404, details: { odataError: { code: 'TableNotFound' } } }); };
  await assert.rejects(store.catalog(true), /missing table/);
});

test('cross-RG provisioning uses selected group even when original RG is full; reserves both resource types', async t => {
  const { manager, store, azure, calls } = await fixture(t);
  await manager.saveCatalog({ providers: [p('group-a')], defaultProviderId: 'group-a' }, 'new');
  azure.resourceGroupUsage = async rg => {
    assert.equal(rg, 'rg-group-a');
    return { uamiIds: [], botIds: [] };
  };
  const uami = await manager.createIdentity('test-id', 'test-bot');
  assert.equal(parseAzureResourceId(uami.id, UAMI_RESOURCE_TYPE).resourceGroup, 'rg-group-a');
  const binding = (await store.binding(botAppId)).value;
  assert.equal(binding.resourceGroup, 'rg-group-a');
  assert.equal(binding.azureBotResourceId, azureResourceId('subscription', 'rg-group-a', BOT_RESOURCE_TYPE, 'test-bot'));
  assert.deepEqual(calls.find(c => c.createUami).placement, { resourceGroup: 'rg-group-a', location: 'eastus2' });
});

test('creation follows configured placement without synthetic RG quota blocks; real errors propagate', async t => {
  const { manager, azure, calls } = await fixture(t);
  await manager.saveCatalog({ providers: [p('group-a')], defaultProviderId: 'group-a' }, 'new');
  azure.resourceGroupUsage = async () => assert.fail('Creation must not perform quota preflight');
  await manager.createIdentity('allowed', 'allowed');
  assert.equal(calls.some(c => c.createUami), true);
  azure.createUami = async () => { throw new Error('Azure actual quota exceeded'); };
  await assert.rejects(manager.createIdentity('next', 'next'), /Azure actual quota/);
});

test('one RG per group; other subscriptions and arbitrary URLs stay rejected', () => {
  const a = p('group-a');
  const b = { ...p('group-b'), resourceId: p('group-b').resourceId.replace('rg-group-b', 'rg-group-a') };
  assert.throws(() => validateCatalog({ providers: [a,b], defaultProviderId: null }, cfg), /own resource group/);
  assert.throws(() => validateCatalog({ providers: [{ ...a, resourceId: a.resourceId.replace('/subscription/', '/other/') }], defaultProviderId: null }, cfg), /subscription/);
});

test('completed rollback references can be retired, active assignments cannot', async t => {
  const { manager, store, migrate } = await fixture(t);
  await manager.saveCatalog({ providers: [p('group-a')], defaultProviderId: null }, 'new');
  await migrate('prepare', 'group-a'); await migrate('commit');
  await assert.rejects(manager.retireProvider('group-a', (await store.catalog()).revision), /assigned bots/);
  await migrate('rollback');
  await manager.retireProvider('group-a', (await store.catalog()).revision);
  assert.equal((await store.catalog()).value.providers.length, 0);
  assert.equal((await store.binding(botAppId)).value.migration, undefined);
});

test('TEST/PROD and instance 0/1 use independent Azure Tables in the same account', async t => {
  const names = ['TWIN_REGISTRY_BACKEND','TWIN_TABLE_ENDPOINT','TWIN_ENVIRONMENT','TWIN_INSTANCE_ID'];
  const prior = names.map(name => process.env[name]);
  t.after(() => names.forEach((name,i) => { if (prior[i] === undefined) delete process.env[name]; else process.env[name] = prior[i]; }));
  const memory = new Map();
  t.mock.method(TableClient.prototype, 'createTable', async () => {});
  t.mock.method(TableClient.prototype, 'getEntity', async function(pk,rk) {
    const row = memory.get(`${this.tableName}/${pk}/${rk}`);
    if (!row) throw Object.assign(new Error('missing'), { statusCode:404, details:{odataError:{code:'ResourceNotFound'}} });
    return row;
  });
  t.mock.method(TableClient.prototype, 'createEntity', async function(entity) {
    memory.set(`${this.tableName}/${entity.partitionKey}/${entity.rowKey}`, {...entity,etag:'etag'});
  });
  process.env.TWIN_REGISTRY_BACKEND = 'table';
  process.env.TWIN_TABLE_ENDPOINT = 'https://fixture.table.core.windows.net';
  const tables = [];
  for (const environment of ['test','prod']) for (const instance of ['0','1']) {
    process.env.TWIN_ENVIRONMENT = environment; process.env.TWIN_INSTANCE_ID = instance;
    const store = await openIdentityStore(cfg);
    tables.push(store.scope.tableName);
    assert.equal((await store.catalog()).revision, 'new');
    await store.saveCatalog({providers:[p(`group-${environment}-${instance}`)],defaultProviderId:null},'new');
  }
  assert.equal(new Set(tables).size, 4);
  assert.equal(memory.size, 4);
  assert.equal(identityStoreScope({TWIN_ENVIRONMENT:'test',TWIN_INSTANCE_ID:'0'}).tableName, 'identityproviderstestI0');
  assert.throws(() => identityStoreScope({WEBSITE_SITE_NAME:'relay'}), /explicit test\/prod/);
});

test('legacy external-resource rows cannot gain destructive cross-RG access through the upgrade', async t => {
  const { manager, bot, calls } = await fixture(t);
  delete bot.azureBotResourceId;
  bot.uamiResourceId = azureResourceId('subscription','rg-external',UAMI_RESOURCE_TYPE,'imported-id');
  let deleted = false;
  await assert.rejects(manager.deprovision(bot, async () => {deleted=true}), /ownership must be resolved/);
  assert.equal(deleted,false);
  assert.equal(calls.length,0);
});

test('new identity readiness waits only for explicit propagation responses', async t => {
  const { manager } = await fixture(t);
  await manager.saveCatalog({providers:[p('group-a')],defaultProviderId:'group-a'},'new');
  await manager.provision(botAppId,'/identity/test');
  let calls=0;
  t.mock.method(globalThis,'fetch',async (_url, options)=>{
    calls++;
    const body=JSON.parse(options.body);
    if(calls===1) return Response.json({error:'IDENTITY_NOT_READY'},{status:503,headers:{'Retry-After':'0'}});
    return Response.json({providerId:body.providerId,botAppId:body.botAppId,accessToken:'ready',expiresOnTimestamp:Date.now()+3600000});
  });
  await manager.waitForConnectorReady(botAppId,5000);
  assert.equal(calls,2);
  t.mock.method(globalThis,'fetch',async()=>Response.json({error:'FORBIDDEN'},{status:403}));
  await assert.rejects(manager.waitForConnectorReady(botAppId,5000),/403/);
});

test('configuration add/edit/default changes only touch storage; existing bots survive new-bot disabling', async t => {
  const { manager, store, azure, remote } = await fixture(t);
  azure.providerPlacement = async () => assert.fail('Save must not read Azure');
  t.mock.method(globalThis, 'fetch', async () => assert.fail('Save must not contact providers'));
  const group = { ...p('group-a'), maxIdentities: undefined };
  await manager.upsertProvider(group, 'new');
  await manager.setDefaultProvider('group-a', (await store.catalog()).revision);
  await manager.provision(botAppId, '/identity/test');
  await manager.setDefaultProvider(null, (await store.catalog()).revision);
  await manager.upsertProvider({ ...group, enabled: false, audience: botAppId }, (await store.catalog()).revision);
  assert.equal(remote.length, 0);
  assert.equal((await manager.resolve(botAppId)).id, 'group-a');
  assert.equal((await manager.resolve(botAppId)).audience, botAppId);
  assert.equal(await manager.resolve(secondBot), null);
  assert.equal((await store.catalog()).value.defaultProviderId, null);
  assert.equal((await store.catalog()).value.providers[0].maxIdentities, undefined);
});

test('provider authentication check is explicit and does not rewrite configuration', async t => {
  const { manager, store, remote } = await fixture(t);
  await manager.upsertProvider(p('group-a'), 'new');
  const before = await store.catalog();
  assert.equal(remote.length,0);
  assert.equal((await manager.checkProvider('group-a')).providerId,'group-a');
  assert.equal(remote.length,1);
  assert.ok(remote[0].url.endsWith('/v1/status'));
  assert.deepEqual(await store.catalog(),before);
});

test('random selection validates the whole explicit enabled pool, while legacy catalogs stay unchanged', () => {
  const catalog = { providers: [p('group-a'), p('group-b'), { ...p('disabled'), enabled: false }], defaultProviderId: null };
  assert.deepEqual(validateCatalog(catalog, cfg), catalog);
  assert.deepEqual(validateCatalog({ ...catalog, randomProviderIds: ['group-b', 'group-a'] }, cfg).randomProviderIds, ['group-b', 'group-a']);
  for (const ids of [[], null, 'group-a', [null], ['group-a', 'group-a'], Array(51).fill('group-a')]) {
    assert.throws(() => validateCatalog({ ...catalog, randomProviderIds: ids }, cfg), /1–50 unique/);
  }
  for (const ids of [['missing'], ['disabled'], ['group-a', 'missing'], ['group-a', 'disabled']]) {
    assert.throws(() => validateCatalog({ ...catalog, randomProviderIds: ids }, cfg), /exist and be enabled/);
  }
});

test('new identities use only explicit random candidates; changing selection does not reroute bindings', async t => {
  const { manager, store } = await fixture(t);
  await manager.saveCatalog({ providers: [p('group-a'), p('group-b'), p('default')], defaultProviderId: 'default',
    randomProviderIds: ['group-a', 'group-b'] }, 'new');
  for (let i = 0; i < 12; i++) {
    const id = randomUUID();
    await manager.provision(id, `/identity/${id}`);
    assert.ok(['group-a', 'group-b'].includes((await store.binding(id)).value.providerId));
  }
  await manager.setRandomProviders(['group-a'], (await store.catalog()).revision);
  await manager.provision(botAppId, '/identity/test');
  await manager.setRandomProviders(['group-b'], (await store.catalog()).revision);
  await manager.provision(botAppId, '/identity/test');
  assert.equal((await store.binding(botAppId)).value.providerId, 'group-a');
  await assert.rejects(manager.retireProvider('group-b', (await store.catalog()).revision), /random selection/);
  await assert.rejects(manager.upsertProvider({ ...p('group-b'), enabled: false }, (await store.catalog()).revision), /exist and be enabled/);
  await manager.setRandomProviders(null, (await store.catalog()).revision);
  await manager.provision(secondBot, '/identity/second');
  assert.equal((await store.binding(secondBot)).value.providerId, 'default');
});

test('creation reserves before ARM, survives restart/pool edits, and protects its in-flight provider', async t => {
  const { manager, store, azure, calls, repo } = await fixture(t);
  await manager.saveCatalog({ providers: [p('group-a'), p('group-b')], defaultProviderId: null, randomProviderIds: ['group-a'] }, 'new');
  const createUami = azure.createUami;
  azure.createUami = async () => { throw new Error('ARM create timed out'); };
  await assert.rejects(manager.createIdentity('reserved-id', 'reserved-bot'), /timed out/);
  assert.equal((await store.creation('RESERVED-ID')).value.providerId, 'group-a');
  assert.equal(await store.binding(botAppId), null);
  await manager.setRandomProviders(['group-b'], (await store.catalog()).revision);
  await manager.upsertProvider({ ...p('group-a'), enabled: false }, (await store.catalog()).revision);
  await assert.rejects(manager.retireProvider('group-a', (await store.catalog()).revision), /unfinished identity creation/);
  await assert.rejects(manager.saveCatalog({ providers: [p('group-b')], defaultProviderId: null, randomProviderIds: ['group-b'] },
    (await store.catalog()).revision), /referenced/);
  const reopened = new IdentityStore(undefined, store.file);
  const restarted = new IdentityManager(reopened, cfg, azure, repo);
  azure.createUami = createUami;
  await restarted.createIdentity('reserved-id', 'reserved-bot');
  assert.equal((await reopened.binding(botAppId)).value.providerId, 'group-a');
  assert.equal((await reopened.binding(botAppId)).value.resourceGroup, 'rg-group-a');
  assert.equal((await reopened.creation('reserved-id')).value.botAppId, botAppId);
  assert.equal(calls.find(c => c.createUami).placement.resourceGroup, 'rg-group-a');
  await assert.rejects(restarted.createIdentity('reserved-id', 'other-bot'), /reservation mismatch/);
});

test('attachment failure retains the chosen creation group and legacy local creation remains local', async t => {
  const { manager, store, azure } = await fixture(t);
  const attach = azure.setIdentityBinding;
  azure.setIdentityBinding = async () => { throw new Error('attach unavailable'); };
  await assert.rejects(manager.createIdentity('local-id', 'local-bot'), /attach unavailable/);
  await manager.saveCatalog({ providers: [p('group-a')], defaultProviderId: 'group-a', randomProviderIds: ['group-a'] }, 'new');
  azure.setIdentityBinding = attach;
  await manager.createIdentity('local-id', 'local-bot');
  const binding = (await store.binding(botAppId)).value;
  assert.equal(binding.providerId, null);
  assert.equal(binding.resourceGroup, cfg.azureResourceGroup);
});

test('retry after attachment failure rejects a replacement identity at the same ARM path', async t => {
  const { manager, store, azure } = await fixture(t);
  const attach = azure.setIdentityBinding;
  azure.setIdentityBinding = async () => { throw new Error('attach unavailable'); };
  await assert.rejects(manager.createIdentity('reserved-id', 'reserved-bot'), /attach unavailable/);
  assert.equal((await store.creation('reserved-id')).value.botAppId, undefined);
  const createUami = azure.createUami;
  azure.createUami = async (...args) => ({ ...await createUami(...args), clientId: secondBot });
  azure.setIdentityBinding = async () => assert.fail('Must not attach a replacement identity');
  await assert.rejects(manager.createIdentity('reserved-id', 'reserved-bot'), /identity was replaced/);
  assert.equal(await store.binding(secondBot), null);
  assert.equal((await store.binding(botAppId)).value.providerId, null);
  azure.createUami = createUami;
  azure.setIdentityBinding = attach;
  await manager.createIdentity('reserved-id', 'reserved-bot');
  assert.equal((await store.creation('reserved-id')).value.botAppId, botAppId);
});

test('pre-upgrade in-flight bindings retain their creation group even after migration or a pool change', async t => {
  const { manager, store, calls } = await fixture(t);
  await manager.saveCatalog({ providers: [p('group-a'), p('group-b')], defaultProviderId: 'group-b', randomProviderIds: ['group-b'] }, 'new');
  await store.saveBinding({
    botAppId, providerId: 'group-b', uamiResourceId: azureResourceId('subscription', 'rg-group-a', UAMI_RESOURCE_TYPE, 'legacy-id'),
    azureBotResourceId: azureResourceId('subscription', 'rg-group-a', BOT_RESOURCE_TYPE, 'legacy-bot'),
    migration: { source: 'group-a', target: 'group-b', phase: 'switched' }, updatedAt: '',
  }, 'new');
  await manager.createIdentity('legacy-id', 'legacy-bot');
  assert.equal(calls.find(c => c.createUami).placement.resourceGroup, 'rg-group-a');
  assert.equal(calls.find(c => c.attached).site, p('group-b').resourceId);
  assert.equal((await store.binding(botAppId)).value.migration.phase, 'switched');
  assert.equal((await store.binding(botAppId)).value.providerId, 'group-b');
});

test('invalid persisted pools and reservation write failures fail before Azure without fallback', async t => {
  const { manager, store, calls } = await fixture(t);
  for (const randomProviderIds of [[], ['missing'], ['group-a', 'disabled']]) {
    await store.saveCatalog({ providers: [p('group-a'), { ...p('disabled'), enabled: false }], defaultProviderId: 'group-a', randomProviderIds },
      (await store.catalog()).revision);
    await assert.rejects(manager.createIdentity('invalid-id', 'invalid-bot'), /unique|exist and be enabled/);
    assert.equal(await store.creation('invalid-id'), null);
  }
  await store.saveCatalog({ providers: [], defaultProviderId: null }, (await store.catalog()).revision);
  t.mock.method(store, 'saveCreation', async () => { throw new Error('storage unavailable'); });
  await assert.rejects(manager.createIdentity('invalid-id', 'invalid-bot'), /storage unavailable/);
  assert.equal(calls.length, 0);
});

test('explicit migration targets ignore the random new-identity pool', async t => {
  const { manager, migrate } = await fixture(t);
  await manager.saveCatalog({ providers: [p('group-a'), p('group-b')], defaultProviderId: null, randomProviderIds: ['group-b'] }, 'new');
  assert.equal((await migrate('prepare', 'group-a')).migration.target, 'group-a');
  assert.equal((await migrate('commit')).providerId, 'group-a');
});
