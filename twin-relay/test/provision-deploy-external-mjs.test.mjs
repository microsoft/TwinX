// Copyright (c) Microsoft Corporation.
// Licensed under the MIT License.

import assert from 'node:assert/strict';
import { spawnSync } from 'node:child_process';
import { existsSync, mkdirSync, mkdtempSync, readFileSync, rmSync, writeFileSync } from 'node:fs';
import { tmpdir } from 'node:os';
import { join } from 'node:path';
import test from 'node:test';
import { inflateRawSync } from 'node:zlib';

import {
  createZipArchive,
  resolveAzInvocation,
  resolveNpmInvocation,
} from '../../scripts/azure-deploy-common.mjs';
import { runProvisionExternal } from '../scripts/provision-external.mjs';
import { runDeployExternal } from '../scripts/deploy-external.mjs';

function readZipEntries(zipPath) {
  const buf = readFileSync(zipPath);
  const eocdOffset = buf.lastIndexOf(Buffer.from([0x50, 0x4b, 0x05, 0x06]));
  assert.ok(eocdOffset >= 0, 'ZIP EOCD signature missing');
  const count = buf.readUInt16LE(eocdOffset + 10);
  let cdPos = buf.readUInt32LE(eocdOffset + 16);
  const entries = new Map();
  for (let i = 0; i < count; i++) {
    assert.equal(buf.readUInt32LE(cdPos), 0x02014b50, 'central directory header signature');
    const method = buf.readUInt16LE(cdPos + 10);
    const compSize = buf.readUInt32LE(cdPos + 20);
    const nameLen = buf.readUInt16LE(cdPos + 28);
    const extraLen = buf.readUInt16LE(cdPos + 30);
    const commentLen = buf.readUInt16LE(cdPos + 32);
    const localOffset = buf.readUInt32LE(cdPos + 42);
    const name = buf.subarray(cdPos + 46, cdPos + 46 + nameLen).toString('utf8');
    assert.equal(buf.readUInt32LE(localOffset), 0x04034b50, 'local file header signature');
    const lNameLen = buf.readUInt16LE(localOffset + 26);
    const lExtraLen = buf.readUInt16LE(localOffset + 28);
    const dataStart = localOffset + 30 + lNameLen + lExtraLen;
    const rawComp = buf.subarray(dataStart, dataStart + compSize);
    const data = method === 8 ? inflateRawSync(rawComp) : rawComp;
    entries.set(name, data.toString('utf8'));
    cdPos += 46 + nameLen + extraLen + commentLen;
  }
  return entries;
}

const REPO_ROOT = join(import.meta.dirname, '..', '..');
const COMMON_PATH = join(REPO_ROOT, 'scripts', 'azure-deploy-common.mjs');
const PROVISION_PATH = join(import.meta.dirname, '..', 'scripts', 'provision-external.mjs');
const DEPLOY_PATH = join(import.meta.dirname, '..', 'scripts', 'deploy-external.mjs');

const TENANT_ID = '11111111-2222-4333-8444-555555555555';
const SUB_ID = 'aaaaaaaa-bbbb-4ccc-8ddd-eeeeeeeeeeee';
const APP_REG_ID = '22222222-3333-4444-8555-666666666666';

const FORBIDDEN_INTERNAL_RE =
  /client[_-]secret|generate-sas|--account-key|storage account keys/i;

function runNodeScript(scriptPath, args) {
  return spawnSync(process.execPath, [scriptPath, ...args], {
    encoding: 'utf8',
    cwd: join(import.meta.dirname, '..'),
    timeout: 30_000,
  });
}

test('relay .mjs scripts and shared helper contain zero internal defaults, secrets, or shell execution', () => {
  for (const filePath of [COMMON_PATH, PROVISION_PATH, DEPLOY_PATH]) {
    const source = readFileSync(filePath, 'utf8');
    assert.doesNotMatch(source, FORBIDDEN_INTERNAL_RE, `forbidden string in ${filePath}`);
    assert.doesNotMatch(source, /\bshell\s*:\s*true\b|\bexecSync\s*\(/, `shell exec in ${filePath}`);
  }
});

function statePath(t) {
  const dir = mkdtempSync(join(tmpdir(), 'relay-state-'));
  t.after(() => rmSync(dir, { recursive: true, force: true }));
  return join(dir, 'deployment target.json');
}

test('provision-external.mjs --plan-only runs offline via CLI without writing state', t => {
  const file = statePath(t);
  const res = runNodeScript(PROVISION_PATH, [
    '--tenant-id', TENANT_ID,
    '--subscription-id', SUB_ID,
    '--region', 'eastus2',
    '--resource-group', 'rg-contoso-twin',
    '--web-app-name', 'contoso-twin-relay',
    '--admins', 'alice@contoso.example',
    '--portal-shortlink', 'https://twin.contoso.example',
    '--state-file', file,
    '--plan-only',
  ]);
  assert.equal(res.status, 0, res.stderr);
  assert.equal(existsSync(file), false);
  assert.match(res.stdout, new RegExp(`tenant=${TENANT_ID}`));
  assert.match(res.stdout, /Web App: contoso-twin-relay \(https:\/\/contoso-twin-relay\.azurewebsites\.net\)/);
  assert.match(
    res.stdout,
    /Storage: twinext[0-9a-f]{8} \(allowSharedKeyAccess=false, defaultToOAuthAuthentication=true\)/,
  );
  assert.match(res.stdout, /create single-tenant app reg \(contoso-twin-relay-auth\)/);
  assert.match(
    res.stdout,
    /Resource providers: Microsoft\.ManagedIdentity, Microsoft\.Web, Microsoft\.Storage, Microsoft\.BotService/,
  );
  assert.match(res.stdout, /zero client secrets/);
});

test('provision-external.mjs fails fast on invalid or missing inputs before calling az', () => {
  const invalidCases = [
    [['--tenant-id', 'not-a-guid', '--subscription-id', SUB_ID, '--region', 'eastus2', '--resource-group', 'rg-x', '--web-app-name', 'contoso-relay', '--admins', 'a@b.com', '--plan-only'], /tenant-id must be a GUID/],
    [['--tenant-id', TENANT_ID, '--subscription-id', 'not-a-guid', '--region', 'eastus2', '--resource-group', 'rg-x', '--web-app-name', 'contoso-relay', '--admins', 'a@b.com', '--plan-only'], /subscription-id must be a GUID/],
    [['--tenant-id', TENANT_ID, '--subscription-id', SUB_ID, '--region', 'eastus2', '--resource-group', 'rg-x', '--web-app-name', 'x', '--admins', 'a@b.com', '--plan-only'], /Invalid web-app-name/],
    [['--tenant-id', TENANT_ID, '--subscription-id', SUB_ID, '--region', 'eastus2', '--resource-group', 'rg-x', '--web-app-name', 'contoso-relay', '--admins', '   ', '--plan-only'], /admins must be a nonempty/],
    [['--tenant-id', TENANT_ID, '--subscription-id', SUB_ID, '--region', 'eastus2', '--resource-group', 'rg-x', '--web-app-name', 'contoso-relay', '--admins', 'a@b.com', '--storage-account', 'Bad_Name', '--plan-only'], /Invalid storage-account/],
    [['--tenant-id', TENANT_ID, '--subscription-id', SUB_ID, '--region', 'eastus2', '--resource-group', 'rg-x', '--web-app-name', 'contoso-relay', '--admins', 'a@b.com', '--portal-shortlink', 'http://insecure.example', '--plan-only'], /portal-shortlink must be an HTTPS URL/],
    [['--subscription-id', SUB_ID, '--region', 'eastus2', '--resource-group', 'rg-x', '--web-app-name', 'contoso-relay', '--admins', 'a@b.com', '--plan-only'], /Missing required option --tenant-id/],
  ];

  for (const [args, expectedError] of invalidCases) {
    const res = runNodeScript(PROVISION_PATH, args);
    assert.notEqual(res.status, 0, `expected failure for ${args.join(' ')}`);
    assert.match(res.stderr + res.stdout, expectedError);
  }
});

test('provision-external.mjs rejects wrong-tenant subscription before performing any write', async t => {
  const file = statePath(t);
  const calls = [];
  const az = (args) => {
    calls.push(args);
    if (args[0] === 'account' && args[1] === 'show') {
      return '99999999-9999-4999-8999-999999999999';
    }
    throw new Error(`Unexpected az call after tenant mismatch: ${args.join(' ')}`);
  };

  await assert.rejects(
    () =>
      runProvisionExternal(
        [
          '--tenant-id', TENANT_ID,
          '--subscription-id', SUB_ID,
          '--region', 'eastus2',
          '--resource-group', 'rg-contoso-twin',
          '--web-app-name', 'contoso-twin-relay',
          '--admins', 'alice@contoso.example',
          '--state-file', file,
        ],
        { az, log: () => {} },
      ),
    /belongs to tenant 99999999-9999-4999-8999-999999999999, expected/,
  );
  assert.equal(calls.length, 1);
  assert.equal(existsSync(file), false);
});

test('provision-external.mjs executes secretless provisioning and hands only the target to deploy', async t => {
  const file = statePath(t);
  const calls = [];
  const apiPatches = [];
  let capturedFic = null;
  let capturedSettings = null;

  const az = (args, opts = {}) => {
    calls.push(args.join(' '));
    const head = args.slice(0, 3).join(' ');
    if (args[0] === 'account' && args[1] === 'show') return TENANT_ID;
    if (args[0] === 'account' && args[1] === 'set') return '';
    if (args[0] === 'provider' && args[1] === 'show') return { ok: true, stdout: 'Registered', stderr: '' };
    if (args[0] === 'group' && args[1] === 'exists') return 'false';
    if (args[0] === 'group' && args[1] === 'create') return '';
    if (args[0] === 'identity' && args[1] === 'create') return '';
    if (args[0] === 'identity' && args[1] === 'show') {
      return {
        id: `/subscriptions/${SUB_ID}/resourceGroups/rg-contoso-twin/providers/Microsoft.ManagedIdentity/userAssignedIdentities/contoso-twin-relay-portal-id`,
        clientId: 'uami-client-1',
        principalId: 'uami-principal-1',
      };
    }
    if (head === 'role assignment list') {
      return opts.allowFailure ? { ok: true, stdout: '0' } : '0';
    }
    if (head === 'role assignment create') return '';
    if (head === 'appservice plan show') return { ok: false, status: 1, stdout: '', stderr: '' };
    if (head === 'appservice plan create') return '';
    if (args[0] === 'webapp' && args[1] === 'show') return { ok: false, status: 1, stdout: '', stderr: '' };
    if (args[0] === 'webapp' && args[1] === 'create') return '';
    if (head === 'webapp config set') return '';
    if (head === 'webapp identity assign') return '';
    if (head === 'webapp identity show') return 'webapp-sys-principal-1';
    if (head === 'storage account show') {
      if (args.includes('id')) {
        return `/subscriptions/${SUB_ID}/resourceGroups/rg-contoso-twin/providers/Microsoft.Storage/storageAccounts/contosotwin01`;
      }
      if (args.includes('primaryEndpoints.table')) {
        return 'https://contosotwin01.table.core.windows.net';
      }
      return { ok: false, status: 1, stdout: '', stderr: '' };
    }
    if (head === 'storage account create') return '';
    if (args[0] === 'resource' && args[1] === 'update') return '';
    if (head === 'ad signed-in-user show') return 'operator-oid-1';
    if (head === 'storage table create') return '';
    if (head === 'ad app create') return { id: 'app-obj-1', appId: APP_REG_ID };
    if (args[0] === 'rest' && args.includes('PATCH')) {
      const bodyArg = args[args.indexOf('--body') + 1];
      apiPatches.push(JSON.parse(readFileSync(bodyArg.slice(1), 'utf8')));
      return {};
    }
    if (head === 'ad sp show') return { ok: false, status: 1, stdout: '', stderr: '' };
    if (head === 'ad sp create') return {};
    if (head === 'ad app federated-credential' && args[3] === 'list') return [];
    if (head === 'ad app federated-credential' && args[3] === 'create') {
      const paramArg = args[args.indexOf('--parameters') + 1];
      capturedFic = JSON.parse(readFileSync(paramArg.slice(1), 'utf8'));
      return {};
    }
    if (head === 'webapp config appsettings') {
      const settingsArg = args[args.indexOf('--settings') + 1];
      capturedSettings = JSON.parse(readFileSync(settingsArg.slice(1), 'utf8'));
      return '';
    }
    throw new Error(`Unexpected az call: ${args.join(' ')}`);
  };

  await runProvisionExternal(
    [
      '--tenant-id', TENANT_ID,
      '--subscription-id', SUB_ID,
      '--region', 'eastus2',
      '--resource-group', 'rg-contoso-twin',
      '--web-app-name', 'contoso-twin-relay',
      '--storage-account', 'contosotwin01',
      '--admins', 'alice@contoso.example',
      '--portal-shortlink', 'https://twin.contoso.example',
      '--admin-contacts', 'Alice <alice@contoso.example>',
      '--state-file', file,
    ],
    { az, sleep: async () => {}, log: () => {}, retryDelayMs: 0, tableRetryDelayMs: 0 },
  );

  assert.ok(capturedSettings && capturedFic);
  const target = JSON.parse(readFileSync(file, 'utf8'));
  assert.deepEqual(target, {
    'tenant-id': TENANT_ID,
    'subscription-id': SUB_ID,
    'resource-group': 'rg-contoso-twin',
    'web-app-name': 'contoso-twin-relay',
    'service-plan': 'contoso-twin-relay-plan',
    'storage-account': 'contosotwin01',
  });
  const plan = ['--plan-only', '--environment', 'test'];
  const saved = runNodeScript(DEPLOY_PATH, ['--state-file', file, ...plan]);
  const explicit = runNodeScript(DEPLOY_PATH, [
    ...Object.entries(target).flatMap(([key, value]) => [`--${key}`, value]), ...plan,
  ]);
  assert.equal(saved.status, 0, saved.stderr);
  assert.equal(explicit.status, 0, explicit.stderr);
  assert.equal(saved.stdout, explicit.stdout);
  const settingsMap = Object.fromEntries(capturedSettings.map((s) => [s.name, s.value]));
  assert.equal(settingsMap.TWIN_AAD_TENANT_ID, TENANT_ID);
  assert.equal(settingsMap.TWIN_AAD_AUDIENCE, APP_REG_ID);
  assert.equal(settingsMap.TWIN_UAMI_CLIENT_ID, 'uami-client-1');
  assert.equal(settingsMap.TWIN_WAM_OIDC_ENABLED, 'true');
  assert.equal(settingsMap.TWIN_PUBLIC_BASE_URL, 'https://contoso-twin-relay.azurewebsites.net');
  assert.equal(settingsMap.TWIN_AZURE_SUBSCRIPTION_ID, SUB_ID);
  assert.equal(settingsMap.TWIN_AZURE_RESOURCE_GROUP, 'rg-contoso-twin');
  assert.equal(settingsMap.TWIN_ADMINS, 'alice@contoso.example');
  assert.equal(settingsMap.TWIN_PORTAL_SHORTLINK, 'https://twin.contoso.example');
  assert.equal(settingsMap.TWIN_ADMIN_CONTACTS, 'Alice <alice@contoso.example>');
  assert.equal(settingsMap.TWIN_COOKIE_SECRET, undefined);
  assert.equal(settingsMap.TWIN_COMMUNITY_URL, undefined);

  assert.equal(capturedFic.issuer, `https://login.microsoftonline.com/${TENANT_ID}/v2.0`);
  assert.equal(capturedFic.subject, 'uami-principal-1');
  assert.deepEqual(capturedFic.audiences, ['api://AzureADTokenExchange']);

  assert.equal(apiPatches.length, 2);
  assert.deepEqual(apiPatches[0].identifierUris, [`api://${APP_REG_ID}`]);
  assert.deepEqual(apiPatches[0].publicClient.redirectUris, [
    `ms-appx-web://Microsoft.AAD.BrokerPlugin/${APP_REG_ID}`,
    'http://localhost',
  ]);
  assert.equal(apiPatches[0].api.oauth2PermissionScopes[0].value, 'twin.connect');
  const scopeId = apiPatches[0].api.oauth2PermissionScopes[0].id;
  assert.equal(apiPatches[1].api.preAuthorizedApplications[0].appId, '04b07795-8ddb-461a-bbee-02f9e1bf7b46');
  assert.deepEqual(apiPatches[1].api.preAuthorizedApplications[0].delegatedPermissionIds, [scopeId]);

  assert.ok(calls.some((c) => c.includes('--allow-shared-key-access false') && c.includes('--allow-blob-public-access false')));
  assert.ok(calls.some((c) => c.includes('properties.defaultToOAuthAuthentication=true')));
  assert.ok(calls.some((c) => c.includes('storage table create --account-name contosotwin01 --name registry --auth-mode login')));
  assert.ok(calls.some((c) => c.includes('--sign-in-audience AzureADMyOrg')));
  assert.ok(!calls.some((c) => c.startsWith('provider register')));
  assert.ok(!calls.some((c) => /credential reset|client.secret|account-key/i.test(c)));
});

test('provision-external.mjs registers missing Azure resource providers and fails fast with actionable error on register failure', async () => {
  const baseArgs = [
    '--tenant-id', TENANT_ID,
    '--subscription-id', SUB_ID,
    '--region', 'eastus2',
    '--resource-group', 'rg-contoso-twin',
    '--web-app-name', 'contoso-twin-relay',
    '--admins', 'alice@contoso.example',
  ];

  // Case 1: Only unregistered / registering providers trigger `az provider register --wait`.
  const states = {
    'Microsoft.ManagedIdentity': 'Registered',
    'Microsoft.Web': 'NotRegistered',
    'Microsoft.Storage': 'Registered',
    'Microsoft.BotService': 'Registering',
  };
  const registered = [];
  const azRegisterSuccess = (args) => {
    if (args[0] === 'account' && args[1] === 'show') return TENANT_ID;
    if (args[0] === 'account' && args[1] === 'set') return '';
    if (args[0] === 'provider' && args[1] === 'show') {
      const ns = args[args.indexOf('--namespace') + 1];
      return { ok: true, stdout: states[ns] ?? 'NotRegistered', stderr: '' };
    }
    if (args[0] === 'provider' && args[1] === 'register') {
      const ns = args[args.indexOf('--namespace') + 1];
      assert.ok(args.includes('--wait'), 'provider register must wait for completion');
      registered.push(ns);
      return { ok: true, stdout: '', stderr: '' };
    }
    if (args[0] === 'group' && args[1] === 'exists') {
      throw new Error('STOP_AFTER_PROVIDERS');
    }
    throw new Error(`Unexpected az call: ${args.join(' ')}`);
  };

  await assert.rejects(
    () => runProvisionExternal(baseArgs, { az: azRegisterSuccess, log: () => {} }),
    /STOP_AFTER_PROVIDERS/,
  );
  assert.deepEqual(registered, ['Microsoft.Web', 'Microsoft.BotService']);

  // Case 2: Insufficient subscription permissions to register fails fast before RG creation.
  let touchedGroup = false;
  const azRegisterFail = (args) => {
    if (args[0] === 'account' && args[1] === 'show') return TENANT_ID;
    if (args[0] === 'account' && args[1] === 'set') return '';
    if (args[0] === 'provider' && args[1] === 'show') {
      const ns = args[args.indexOf('--namespace') + 1];
      return { ok: true, stdout: ns === 'Microsoft.BotService' ? 'NotRegistered' : 'Registered', stderr: '' };
    }
    if (args[0] === 'provider' && args[1] === 'register') {
      return { ok: false, status: 1, stdout: '', stderr: 'AuthorizationFailed: missing register/action' };
    }
    if (args[0] === 'group') {
      touchedGroup = true;
    }
    throw new Error(`Unexpected az call: ${args.join(' ')}`);
  };

  await assert.rejects(
    () => runProvisionExternal(baseArgs, { az: azRegisterFail, log: () => {} }),
    /Failed to register Azure resource provider Microsoft\.BotService[\s\S]*az provider register --namespace Microsoft\.BotService --wait/,
  );
  assert.equal(touchedGroup, false);
});

test('provision-external.mjs rejects unsafe existing storage and multi-tenant existing AppReg', async () => {
  const baseArgs = [
    '--tenant-id', TENANT_ID,
    '--subscription-id', SUB_ID,
    '--region', 'eastus2',
    '--resource-group', 'rg-contoso-twin',
    '--web-app-name', 'contoso-twin-relay',
    '--storage-account', 'contosotwin01',
    '--admins', 'alice@contoso.example',
  ];

  const unsafeStorageAz = (args, opts = {}) => {
    const head = args.slice(0, 3).join(' ');
    if (args[0] === 'account' && args[1] === 'show') return TENANT_ID;
    if (args[0] === 'account' && args[1] === 'set') return '';
    if (args[0] === 'provider' && args[1] === 'show') return { ok: true, stdout: 'Registered', stderr: '' };
    if (args[0] === 'group' && args[1] === 'exists') return 'true';
    if (args[0] === 'identity' && args[1] === 'create') return '';
    if (args[0] === 'identity' && args[1] === 'show') return { id: '/uami', clientId: 'c1', principalId: 'p1' };
    if (head === 'role assignment list') return opts.allowFailure ? { ok: true, stdout: '1' } : '1';
    if (head === 'appservice plan show') return { ok: true, value: { name: 'plan' } };
    if (args[0] === 'webapp' && args[1] === 'show') return { ok: true, value: { name: 'app' } };
    if (head === 'webapp config set' || head === 'webapp identity assign') return '';
    if (head === 'webapp identity show') return 'sys-p1';
    if (head === 'storage account show') {
      return { ok: true, value: { allowSharedKeyAccess: true, defaultToOAuthAuthentication: true } };
    }
    throw new Error(`Unexpected az call: ${args.join(' ')}`);
  };

  await assert.rejects(
    () => runProvisionExternal(baseArgs, { az: unsafeStorageAz, log: () => {} }),
    /allowSharedKeyAccess=false and defaultToOAuthAuthentication=true/,
  );

  const multiTenantAppAz = (args, opts = {}) => {
    const head = args.slice(0, 3).join(' ');
    if (head === 'storage account show') {
      if (args.includes('id')) return '/storage';
      if (args.includes('primaryEndpoints.table')) return 'https://contosotwin01.table.core.windows.net';
      return { ok: true, value: { allowSharedKeyAccess: false, defaultToOAuthAuthentication: true } };
    }
    if (head === 'ad signed-in-user show') return 'op1';
    if (head === 'storage table create') return '';
    if (head === 'ad app show') {
      return {
        appId: APP_REG_ID,
        signInAudience: 'AzureADMultipleOrgs',
        api: { oauth2PermissionScopes: [{ value: 'twin.connect', isEnabled: true }] },
      };
    }
    return unsafeStorageAz(args, opts);
  };

  await assert.rejects(
    () =>
      runProvisionExternal([...baseArgs, '--app-reg-app-id', APP_REG_ID], {
        az: multiTenantAppAz,
        log: () => {},
      }),
    /signInAudience=AzureADMultipleOrgs[\s\S]*AzureADMyOrg/,
  );
});

test('provision-external.mjs idempotently ensures Public Client redirect URIs when reusing an existing AppReg', async () => {
  const baseArgs = [
    '--tenant-id', TENANT_ID,
    '--subscription-id', SUB_ID,
    '--region', 'eastus2',
    '--resource-group', 'rg-contoso-twin',
    '--web-app-name', 'contoso-twin-relay',
    '--storage-account', 'contosotwin01',
    '--app-reg-app-id', APP_REG_ID,
    '--admins', 'alice@contoso.example',
  ];

  async function runReuse(existingPublicRedirects) {
    const updateCalls = [];
    let capturedSettings = null;
    const az = (args, opts = {}) => {
      const head = args.slice(0, 3).join(' ');
      if (args[0] === 'account' && args[1] === 'show') return TENANT_ID;
      if (args[0] === 'account' && args[1] === 'set') return '';
      if (args[0] === 'provider' && args[1] === 'show') return { ok: true, stdout: 'Registered', stderr: '' };
      if (args[0] === 'group' && args[1] === 'exists') return 'true';
      if (args[0] === 'identity' && args[1] === 'create') return '';
      if (args[0] === 'identity' && args[1] === 'show') return { id: '/uami', clientId: 'c1', principalId: 'p1' };
      if (head === 'role assignment list') return opts.allowFailure ? { ok: true, stdout: '1' } : '1';
      if (head === 'appservice plan show') return { ok: true, value: { name: 'plan' } };
      if (args[0] === 'webapp' && args[1] === 'show') return { ok: true, value: { name: 'app' } };
      if (head === 'webapp config set' || head === 'webapp identity assign') return '';
      if (head === 'webapp identity show') return 'sys-p1';
      if (head === 'storage account show') {
        if (args.includes('id')) return '/storage';
        if (args.includes('primaryEndpoints.table')) return 'https://contosotwin01.table.core.windows.net';
        return { ok: true, value: { allowSharedKeyAccess: false, defaultToOAuthAuthentication: true } };
      }
      if (head === 'ad signed-in-user show') return 'op1';
      if (head === 'storage table create') return '';
      if (head === 'ad app show') {
        return {
          appId: APP_REG_ID,
          signInAudience: 'AzureADMyOrg',
          web: { redirectUris: ['https://contoso-twin-relay.azurewebsites.net/portal/auth/callback'] },
          publicClient: { redirectUris: existingPublicRedirects },
          api: { oauth2PermissionScopes: [{ value: 'twin.connect', isEnabled: true }] },
        };
      }
      if (head === 'ad app update') {
        updateCalls.push(args);
        return '';
      }
      if (head === 'ad app federated-credential' && args[3] === 'list') {
        return [{ issuer: `https://login.microsoftonline.com/${TENANT_ID}/v2.0`, subject: 'p1', audiences: ['api://AzureADTokenExchange'] }];
      }
      if (head === 'webapp config appsettings') {
        const settingsArg = args[args.indexOf('--settings') + 1];
        capturedSettings = JSON.parse(readFileSync(settingsArg.slice(1), 'utf8'));
        return '';
      }
      throw new Error(`Unexpected az call: ${args.join(' ')}`);
    };
    await runProvisionExternal(baseArgs, { az, sleep: async () => {}, log: () => {}, retryDelayMs: 0, tableRetryDelayMs: 0 });
    return { updateCalls, settingsMap: Object.fromEntries(capturedSettings.map((s) => [s.name, s.value])) };
  }

  const added = await runReuse(['http://custom.local']);
  assert.equal(added.updateCalls.length, 1);
  assert.deepEqual(added.updateCalls[0], [
    'ad', 'app', 'update', '--id', APP_REG_ID, '--public-client-redirect-uris',
    'http://custom.local',
    `ms-appx-web://Microsoft.AAD.BrokerPlugin/${APP_REG_ID}`,
    'http://localhost',
    '-o', 'none',
  ]);
  assert.equal(added.settingsMap.TWIN_WAM_OIDC_ENABLED, 'true');

  const alreadyPresent = await runReuse([
    `ms-appx-web://Microsoft.AAD.BrokerPlugin/${APP_REG_ID}`,
    'http://localhost',
  ]);
  assert.equal(alreadyPresent.updateCalls.length, 0, 'idempotent reuse must skip update when URIs are already configured');
});

test('state handoff rejects overwrite, invalid data, injected options and conflicting targets before az', async t => {
  const file = statePath(t);
  const calls = [];
  const deps = { az: args => calls.push(args), log: () => {} };
  const flags = ['--state-file', file];
  const target = {
    'tenant-id': TENANT_ID, 'subscription-id': SUB_ID, 'resource-group': 'rg-demo',
    'web-app-name': 'demo-relay', 'service-plan': 'demo-plan', 'storage-account': 'demostorage',
  };
  await assert.rejects(runDeployExternal(flags, deps), /ENOENT/);
  for (const invalid of ['{', 'null', '{}', JSON.stringify({ ...target, 'skip-rbac-check': true }),
    JSON.stringify({ ...target, 'tenant-id': [TENANT_ID] }), JSON.stringify({ ...target, 'service-plan': '' })]) {
    writeFileSync(file, invalid);
    await assert.rejects(runDeployExternal(flags, deps), /Invalid --state-file/);
  }
  writeFileSync(file, JSON.stringify({ ...target, 'storage-account': 'invalid_name' }));
  await assert.rejects(runDeployExternal(flags, deps), /Invalid storage-account/);
  writeFileSync(file, JSON.stringify(target));
  await assert.rejects(runDeployExternal([...flags, '--web-app-name', 'other-relay'], deps), /conflicts/);
  await assert.rejects(runProvisionExternal([
    ...flags, '--tenant-id', TENANT_ID, '--subscription-id', SUB_ID, '--region', 'eastus2',
    '--resource-group', 'rg-demo', '--web-app-name', 'demo-relay', '--admins', 'admin@contoso.example',
  ], deps), /already exists/);
  assert.deepEqual(JSON.parse(readFileSync(file, 'utf8')), target);
  assert.deepEqual(calls, []);
});

test('deploy-external.mjs --plan-only runs offline, validates required flags, and rejects wrong tenant', async () => {
  const planArgs = [
    '--tenant-id', TENANT_ID,
    '--subscription-id', SUB_ID,
    '--resource-group', 'rg-contoso-twin',
    '--web-app-name', 'contoso-twin-relay',
    '--service-plan', 'contoso-twin-relay-plan',
    '--storage-account', 'contosotwin01',
    '--plan-only',
  ];
  const okRes = runNodeScript(DEPLOY_PATH, planArgs);
  assert.equal(okRes.status, 0, okRes.stderr);
  assert.match(okRes.stdout, /deploy=RunFromPackage/);
  assert.match(okRes.stdout, /rg-contoso-twin\/contosotwin01\/rfp-package/);

  const missingPlan = runNodeScript(DEPLOY_PATH, planArgs.filter((x) => x !== '--service-plan' && x !== 'contoso-twin-relay-plan'));
  assert.notEqual(missingPlan.status, 0);
  assert.match(missingPlan.stderr, /Missing required option --service-plan/);

  const calls = [];
  await assert.rejects(
    () =>
      runDeployExternal(
        planArgs.filter((x) => x !== '--plan-only'),
        {
          az: (args) => {
            calls.push(args);
            return '99999999-9999-4999-8999-999999999999';
          },
          log: () => {},
        },
      ),
    /belongs to tenant 99999999-9999-4999-8999-999999999999, expected/,
  );
  assert.equal(calls.length, 1);
});

test('deploy-external.mjs packages POSIX zip, mounts via AAD Run-From-Package, and rolls back on health failure', async () => {
  const workDir = mkdtempSync(join(tmpdir(), 'twin-relay-deploy-test-'));
  let uploadedZip = null;
  try {
    mkdirSync(join(workDir, 'dist-deploy', 'public'), { recursive: true });
    writeFileSync(join(workDir, 'dist-deploy', 'index.js'), 'console.log("ok");\n', 'utf8');
    writeFileSync(join(workDir, 'dist-deploy', 'public', 'index.html'), '<h1>ok</h1>', 'utf8');
    writeFileSync(join(workDir, 'package.json'), '{"name":"twin-relay","type":"module"}\n', 'utf8');

    const capturedSettingsWrites = [];
    const deletedSettings = [];
    const makeMockAz = () => (args) => {
      const head = args.slice(0, 3).join(' ');
      if (args[0] === 'account' && args[1] === 'show') return TENANT_ID;
      if (args[0] === 'account' && args[1] === 'set') return '';
      if (args[0] === 'webapp' && args[1] === 'show') {
        return {
          location: 'East US 2',
          serverFarmId: `/subscriptions/${SUB_ID}/resourceGroups/rg-contoso-twin/providers/Microsoft.Web/serverfarms/contoso-plan`,
        };
      }
      if (head === 'storage account show') {
        if (args.includes('id')) {
          return `/subscriptions/${SUB_ID}/resourceGroups/rg-contoso-twin/providers/Microsoft.Storage/storageAccounts/contosotwin01`;
        }
        return {
          id: `/subscriptions/${SUB_ID}/resourceGroups/rg-contoso-twin/providers/Microsoft.Storage/storageAccounts/contosotwin01`,
          location: 'eastus2',
          allowSharedKeyAccess: false,
          defaultToOAuthAuthentication: true,
          allowBlobPublicAccess: false,
          minimumTlsVersion: 'TLS1_2',
        };
      }
      if (head === 'webapp config appsettings' && args[3] === 'list') {
        return [
          { name: 'TWIN_AAD_TENANT_ID', value: TENANT_ID },
          { name: 'TWIN_ENVIRONMENT', value: 'prod' },
          { name: 'TWIN_INSTANCE_ID', value: '0' },
          { name: 'TWIN_REGISTRY_BACKEND', value: 'table' },
          { name: 'TWIN_TABLE_ENDPOINT', value: 'https://contosotwin01.table.core.windows.net' },
          { name: 'WEBSITE_RUN_FROM_PACKAGE', value: 'https://contosotwin01.blob.core.windows.net/rfp-package/prev.zip' },
          { name: 'TWIN_COOKIE_SECRET', value: 'legacy' },
        ];
      }
      if (head === 'ad signed-in-user show') return 'op-oid';
      if (head === 'role assignment list') return [{ principalId: 'op-oid' }, { principalId: 'app-oid' }];
      if (args[0] === 'rest') {
        return {
          value: [
            { name: 'registry' },
            { name: 'adminsettings' },
            { name: 'conversationrefs' },
            { name: 'presenceevents' },
            { name: 'identityprovidersprodI0' },
            { name: 'userroutes' },
            { name: 'routeconfig' },
            { name: 'userbypass' },
          ],
        };
      }
      if (head === 'webapp identity show') return 'app-oid';
      if (head === 'storage container create') return '';
      if (head === 'storage blob upload') {
        uploadedZip = args[args.indexOf('-f') + 1];
        return '';
      }
      if (head === 'webapp config appsettings' && args[3] === 'set') {
        const file = args[args.indexOf('--settings') + 1].slice(1);
        capturedSettingsWrites.push(JSON.parse(readFileSync(file, 'utf8')));
        return '';
      }
      if (head === 'webapp config appsettings' && args[3] === 'delete') {
        deletedSettings.push(args[args.indexOf('--setting-names') + 1]);
        return '';
      }
      if (head === 'webapp config set' || (args[0] === 'webapp' && args[1] === 'restart')) return '';
      throw new Error(`Unexpected az call: ${args.join(' ')}`);
    };

    const deployArgs = [
      '--tenant-id', TENANT_ID,
      '--subscription-id', SUB_ID,
      '--resource-group', 'rg-contoso-twin',
      '--web-app-name', 'contoso-twin-relay',
      '--service-plan', 'contoso-plan',
      '--storage-account', 'contosotwin01',
      '--skip-build',
      '--skip-npm-install',
    ];

    const fixedUuid = 'abcdef12-3456-4789-8abc-def012345678';
    const expectedDepId = fixedUuid.replaceAll('-', '');

    const result = await runDeployExternal(deployArgs, {
      az: makeMockAz(),
      rootDir: workDir,
      randomUUID: () => fixedUuid,
      runGit: (args) => (args[0] === 'rev-parse' ? '1234abc' : ''),
      sleep: async () => {},
      log: () => {},
      warn: () => {},
      healthMaxAttempts: 2,
      healthPollDelayMs: 0,
      fetch: async (url) => {
        if (url.endsWith('/api/health')) {
          return {
            ok: true,
            json: async () => ({
              status: 'ok',
              deploymentId: expectedDepId,
              buildSha: '1234abc',
              uptime: 3.2,
            }),
          };
        }
        return { ok: false, status: 404 };
      },
    });

    assert.equal(result.deploymentId, expectedDepId);
    assert.deepEqual(deletedSettings, ['TWIN_COOKIE_SECRET']);
    const rfpMap = Object.fromEntries(capturedSettingsWrites[0].map((s) => [s.name, s.value]));
    assert.equal(rfpMap.WEBSITE_RUN_FROM_PACKAGE_BLOB_MI_RESOURCE_ID, 'SystemAssigned');
    assert.match(rfpMap.WEBSITE_RUN_FROM_PACKAGE, /^https:\/\/contosotwin01\.blob\.core\.windows\.net\/rfp-package\/contoso-twin-relay-1234abc-/);

    // Verify rollback when health never becomes ready (and verify zip entries use POSIX '/').
    capturedSettingsWrites.length = 0;
    await assert.rejects(
      () =>
        runDeployExternal(deployArgs, {
          az: makeMockAz(),
          rootDir: workDir,
          randomUUID: () => fixedUuid,
          runGit: (args) => (args[0] === 'rev-parse' ? '1234abc' : ''),
          sleep: async () => {},
          log: () => {},
          warn: () => {},
          healthMaxAttempts: 1,
          healthPollDelayMs: 0,
          fetch: async () => ({ ok: false, status: 503 }),
        }),
      /did not report package DEPLOYMENT_ID=/,
    );
    assert.equal(capturedSettingsWrites.length, 2);
    assert.equal(
      capturedSettingsWrites[1][0].value,
      'https://contosotwin01.blob.core.windows.net/rfp-package/prev.zip',
    );
    assert.ok(uploadedZip);
    const entries = readZipEntries(uploadedZip);
    const names = [...entries.keys()].sort();
    assert.ok(names.every((n) => !n.includes('\\')), `backslashes found in zip entries: ${names}`);
    assert.ok(names.includes('dist/index.js'));
    assert.ok(names.includes('dist/deploy-marker.json'));
    assert.ok(names.includes('package.json'));
    assert.equal(entries.get('dist/index.js'), 'console.log("ok");\n');
    assert.ok(!uploadedZip.startsWith(workDir), 'deploy zip must live in tmpdir, not dirtying repo root');
  } finally {
    if (uploadedZip) rmSync(uploadedZip, { force: true });
    rmSync(workDir, { recursive: true, force: true });
  }
});

test('cross-platform helpers resolve az/npm safely on POSIX and Windows and build POSIX zips', async () => {
  assert.deepEqual(resolveAzInvocation(['account', 'show'], {}, 'linux').file, 'az');
  assert.deepEqual(resolveAzInvocation(['account', 'show'], {}, 'darwin').file, 'az');
  assert.deepEqual(resolveNpmInvocation(['run', 'build'], {}, 'linux').file, 'npm');

  const fakeWin = mkdtempSync(join(tmpdir(), 'twin-win-az-'));
  try {
    const wbin = join(fakeWin, 'wbin');
    mkdirSync(wbin, { recursive: true });
    writeFileSync(join(fakeWin, 'python.exe'), '');
    writeFileSync(join(wbin, 'az.cmd'), '@echo off\n');

    const msiInv = resolveAzInvocation(['account', 'show'], { PATH: wbin }, 'win32');
    assert.equal(msiInv.file, join(fakeWin, 'python.exe'));
    assert.deepEqual(msiInv.args, ['-IBm', 'azure.cli', 'account', 'show']);
    assert.equal(msiInv.env.AZ_INSTALLER, 'MSI');

    // Non-MSI .cmd shim rejects shell metacharacters and quotes parentheses/delimiters safely.
    const shimDir = join(fakeWin, 'shim');
    mkdirSync(shimDir, { recursive: true });
    writeFileSync(join(shimDir, 'az.cmd'), '@echo off\n');
    assert.throws(
      () => resolveAzInvocation(['--foo', 'bar&calc'], { PATH: shimDir }, 'win32'),
      /Refusing to pass shell-metacharacter argument/,
    );
    const parenInv = resolveAzInvocation(['role', 'assignment', 'list', '--query', 'length(@)'], { PATH: shimDir }, 'win32');
    assert.match(parenInv.args[4], /"length\(@\)"/);

    // Non-npm package manager scripts in npm_execpath must not be dispatched as npm.
    const fakeNodeBin = join(fakeWin, 'node', 'node.exe');
    const fakePnpm = join(fakeWin, 'pnpm.cjs');
    const fakeNpmExe = join(shimDir, 'npm.exe');
    mkdirSync(join(fakeWin, 'node'), { recursive: true });
    writeFileSync(fakeNodeBin, '');
    writeFileSync(fakePnpm, '');
    writeFileSync(fakeNpmExe, '');
    const npmInv = resolveNpmInvocation(
      ['ci'],
      { PATH: shimDir, npm_execpath: fakePnpm },
      'win32',
      fakeNodeBin,
    );
    assert.equal(npmInv.file, fakeNpmExe);

    const srcDir = join(fakeWin, 'src');
    mkdirSync(join(srcDir, 'nested', 'dir'), { recursive: true });
    writeFileSync(join(srcDir, 'nested', 'dir', 'hello.txt'), 'hello-world', 'utf8');
    const outZip = join(fakeWin, 'out.zip');
    const info = createZipArchive([{ dir: srcDir, prefix: 'dist' }], outZip);
    assert.equal(info.fileCount, 1);
    const parsed = readZipEntries(outZip);
    assert.deepEqual([...parsed.keys()], ['dist/nested/dir/hello.txt']);
    assert.equal(parsed.get('dist/nested/dir/hello.txt'), 'hello-world');
  } finally {
    rmSync(fakeWin, { recursive: true, force: true });
  }
});
