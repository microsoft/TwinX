// Copyright (c) Microsoft Corporation.
// Licensed under the MIT License.

import test from 'node:test';
import assert from 'node:assert/strict';
import { DefaultAzureCredential } from '@azure/identity';
import { AzureOps, armRetryDelayMs, isArmConnectError, isArmTimeout } from '../dist/portal/azure-ops.js';
import { TableBackend } from '../dist/registry/table-backend.js';
import { TableClient, TableServiceClient } from '@azure/data-tables';
import { BotsRepo } from '../dist/registry/bots-repo.js';

const prefix = '/subscriptions/subscription/resourceGroups';
const uamiId = `${prefix}/rg-provider/providers/Microsoft.ManagedIdentity/userAssignedIdentities/new-id`;
const botId = `${prefix}/rg-provider/providers/Microsoft.BotService/botServices/new-bot`;
const siteId = `${prefix}/rg-provider/providers/Microsoft.Web/sites/provider`;

test('ARM creates, configures and deletes using captured resource IDs, not relay RG', async t => {
  t.mock.method(DefaultAzureCredential.prototype, 'getToken', async () => ({ token:'test', expiresOnTimestamp:1 }));
  const calls = [];
  t.mock.method(globalThis, 'fetch', async (url, opts) => {
    const path = new URL(url).pathname;
    calls.push({path,method:opts.method,body:opts.body ? JSON.parse(opts.body) : null});
    if (opts.method === 'DELETE') return new Response(null,{status:204});
    if (path === siteId) return Response.json({location:'East US 2'});
    if (path === uamiId) return Response.json({id:uamiId,name:'new-id',properties:{clientId:'client',principalId:'principal'}});
    if (path === botId) return Response.json({id:botId,name:'new-bot',properties:{endpoint:'https://relay/api/messages'}});
    if (path === `${botId}/channels/MsTeamsChannel`) return Response.json({});
    assert.fail(path);
  });
  const azure = new AzureOps({azureSubscriptionId:'subscription',azureResourceGroup:'rg-relay',azureRegion:'westus'});
  const placement = await azure.providerPlacement(siteId);
  const uami = await azure.createUami('new-id', placement);
  const bot = await azure.createAzureBot({botName:'new-bot',botAppId:uami.clientId,displayName:'Test',msiResourceId:uami.id,endpoint:'https://relay/api/messages',iconColor:Buffer.from('icon')});
  await azure.enableTeamsChannel(bot.name,bot.id);
  await azure.deleteAzureBot(bot.name,bot.id);
  await azure.deleteUami(uami.name,uami.id);
  assert.ok(calls.every(c => c.path.includes('/rg-provider/')));
  assert.equal(calls.find(c => c.path === uamiId && c.method === 'PUT').body.location,'eastus2');
  assert.equal(calls.find(c => c.path === botId && c.method === 'PUT').body.properties.endpoint,'https://relay/api/messages');
  await assert.rejects(azure.deleteUami('new-id',uamiId.replace('/subscription/','/foreign/')),/subscription/);
  await assert.rejects(azure.deleteAzureBot('other',botId),/does not match/);
});

test('registry Table roundtrip preserves exact Azure Bot location and manual ownership', async t => {
  let saved;
  t.mock.method(TableClient.prototype,'createTable',async()=>{});
  t.mock.method(TableServiceClient.prototype,'createTable',async()=>{});
  t.mock.method(TableClient.prototype,'upsertEntity',async entity=>{saved=entity;return{etag:'revision'}});
  t.mock.method(TableClient.prototype,'listEntities',function*(){if(saved)yield saved});
  const backend = new TableBackend({endpoint:'https://fixture.table.core.windows.net',tableName:'registry'});
  await backend.init();
  const repo = new BotsRepo(backend);
  await repo.init();
  await repo.create({botAppId:'bot',ownerOid:'owner',ownerUpn:'owner@example.test',ownerDisplayName:'Owner',
    uamiName:'new-id',uamiResourceId:uamiId,azureBotName:'new-bot',azureBotResourceId:botId,
    displayName:'Manual',manifestId:'manifest',provisioningMode:'manual',status:'active'});
  await repo.reload();
  assert.equal(repo.getByBotAppId('bot').azureBotResourceId,botId);
  assert.equal(repo.getByBotAppId('bot').uamiResourceId,uamiId);
  assert.equal(repo.getByBotAppId('bot').provisioningMode,'manual');
});

test('last UAMI removal preserves system identity and omits the user identity map', async t => {
  t.mock.method(DefaultAzureCredential.prototype,'getToken',async()=>({token:'test',expiresOnTimestamp:1}));
  let attached = true;
  t.mock.method(globalThis,'fetch',async (_url, options) => {
    if(options.method === 'PATCH') {
      const body = JSON.parse(options.body);
      assert.deepEqual(body.identity,{type:'SystemAssigned'});
      attached=false;
      return new Response(null,{status:204});
    }
    return Response.json({identity:{type:'SystemAssigned, UserAssigned',userAssignedIdentities:attached?{[uamiId]:{}}:{}}});
  });
  await new AzureOps({}).setIdentityBinding(uamiId,false,siteId);
});

test('ARM 429 retries the identical PUT with a bounded attempt count', async t => {
  t.mock.method(DefaultAzureCredential.prototype,'getToken',async()=>({token:'test',expiresOnTimestamp:1}));
  const calls = [];
  t.mock.method(globalThis,'fetch',async (url, options) => {
    calls.push({url,method:options.method,body:options.body});
    if(calls.length<3) return Response.json({error:{code:'429',message:'temporarily throttled'}},{status:429,headers:{'Retry-After':'0'}});
    return Response.json({id:uamiId,name:'new-id',properties:{clientId:'client',principalId:'principal'}});
  });
  const ops = new AzureOps({azureSubscriptionId:'subscription',azureResourceGroup:'rg-provider',azureRegion:'eastus2'});
  await ops.createUami('new-id');
  assert.equal(calls.length,3);
  assert.deepEqual(calls[0],calls[1]);
  assert.deepEqual(calls[1],calls[2]);
  let failures=0;
  t.mock.method(globalThis,'fetch',async()=>{ failures++; return Response.json({error:{code:'429'}},{status:429,headers:{'Retry-After':'0'}}); });
  await assert.rejects(ops.createUami('new-id'),/429/);
  assert.equal(failures,5);
  assert.equal(armRetryDelayMs(new Headers({'Retry-After':'3'}),'',1),3000);
  assert.equal(armRetryDelayMs(new Headers(), 'Retry after 3 seconds.',1),3000);
  assert.equal(armRetryDelayMs(new Headers({'x-ms-retry-after-ms':'1250'}),'',1),1250);
});

test('ARM pre-connect error classification distinguishes connect timeouts from post-send timeouts', () => {
  const connectTimeout = new TypeError('fetch failed', {
    cause: Object.assign(new Error('Connect Timeout Error'), { code: 'UND_ERR_CONNECT_TIMEOUT' }),
  });
  const dualStackConnect = new TypeError('fetch failed', {
    cause: new AggregateError([
      Object.assign(new Error('connect ETIMEDOUT'), { code: 'ETIMEDOUT', syscall: 'connect' }),
      Object.assign(new Error('connect ENETUNREACH'), { code: 'ENETUNREACH', syscall: 'connect' }),
    ], ''),
  });
  const headersTimeout = new TypeError('fetch failed', {
    cause: Object.assign(new Error('Headers Timeout Error'), { code: 'UND_ERR_HEADERS_TIMEOUT' }),
  });
  const readTimeout = new TypeError('fetch failed', {
    cause: Object.assign(new Error('read ETIMEDOUT'), { code: 'ETIMEDOUT', syscall: 'read' }),
  });
  const mixedAggregate = new TypeError('fetch failed', {
    cause: new AggregateError([
      Object.assign(new Error('connect ETIMEDOUT'), { code: 'ETIMEDOUT', syscall: 'connect' }),
      Object.assign(new Error('read ECONNRESET'), { code: 'ECONNRESET', syscall: 'read' }),
    ], ''),
  });
  const abortTimeout = new DOMException('timed out', 'TimeoutError');

  assert.equal(isArmConnectError(connectTimeout), true);
  assert.equal(isArmTimeout(connectTimeout), false);
  assert.equal(isArmConnectError(dualStackConnect), true);
  assert.equal(isArmTimeout(dualStackConnect), false);
  assert.equal(isArmConnectError(headersTimeout), false);
  assert.equal(isArmTimeout(headersTimeout), true);
  assert.equal(isArmConnectError(readTimeout), false);
  assert.equal(isArmTimeout(readTimeout), true);
  assert.equal(isArmConnectError(mixedAggregate), false);
  assert.equal(isArmConnectError(abortTimeout), false);
  assert.equal(isArmTimeout(abortTimeout), true);
});

test('ARM pre-connect timeouts retry identically with bounded attempts; post-send errors do not retry', async t => {
  t.mock.method(DefaultAzureCredential.prototype, 'getToken', async () => ({ token: 'test', expiresOnTimestamp: 1 }));
  t.mock.timers.enable({ apis: ['setTimeout', 'Date'] });
  const connectTimeout = () => new TypeError('fetch failed', {
    cause: Object.assign(new Error('Connect Timeout Error'), { code: 'UND_ERR_CONNECT_TIMEOUT' }),
  });
  const dualStackConnect = () => new TypeError('fetch failed', {
    cause: new AggregateError([
      Object.assign(new Error('connect ETIMEDOUT'), { code: 'ETIMEDOUT', syscall: 'connect' }),
      Object.assign(new Error('connect ENETUNREACH'), { code: 'ENETUNREACH', syscall: 'connect' }),
    ], ''),
  });
  async function flushRetries(ticks) {
    for (const ms of ticks) {
      for (let i = 0; i < 20; i++) await Promise.resolve();
      t.mock.timers.tick(ms);
    }
  }

  const calls = [];
  t.mock.method(globalThis, 'fetch', async (url, options) => {
    calls.push({ url, method: options.method, body: options.body });
    if (calls.length === 1) throw connectTimeout();
    if (calls.length === 2) throw dualStackConnect();
    return Response.json({ id: uamiId, name: 'new-id', properties: { clientId: 'client', principalId: 'principal' } });
  });
  const ops = new AzureOps({ azureSubscriptionId: 'subscription', azureResourceGroup: 'rg-provider', azureRegion: 'eastus2' });
  const createPending = ops.createUami('new-id');
  await flushRetries([250, 500]);
  const created = await createPending;
  assert.equal(created.clientId, 'client');
  assert.equal(calls.length, 3);
  assert.deepEqual(calls[0], calls[1]);
  assert.deepEqual(calls[1], calls[2]);

  // Persistent connect timeouts stop at 5 attempts.
  let attempts = 0;
  t.mock.method(globalThis, 'fetch', async () => { attempts++; throw connectTimeout(); });
  const exhausted = ops.createUami('new-id');
  // Attach rejection handler before advancing timers so Node never flags an unhandled rejection.
  const exhaustedCheck = assert.rejects(exhausted, /fetch failed/);
  await flushRetries([250, 500, 1000, 2000]);
  await exhaustedCheck;
  assert.equal(attempts, 5);

  // Post-send headers timeout must NOT be retried inside armRequest.
  let postSendAttempts = 0;
  t.mock.method(globalThis, 'fetch', async () => {
    postSendAttempts++;
    throw new TypeError('fetch failed', {
      cause: Object.assign(new Error('Headers Timeout Error'), { code: 'UND_ERR_HEADERS_TIMEOUT' }),
    });
  });
  await assert.rejects(ops.createUami('new-id'), /fetch failed/);
  assert.equal(postSendAttempts, 1);
});
