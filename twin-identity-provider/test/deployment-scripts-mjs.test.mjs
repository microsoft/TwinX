// Copyright (c) Microsoft Corporation.
// Licensed under the MIT License.

import assert from 'node:assert/strict';
import { spawnSync } from 'node:child_process';
import { mkdirSync, mkdtempSync, readFileSync, rmSync, writeFileSync } from 'node:fs';
import { tmpdir } from 'node:os';
import { join } from 'node:path';
import test from 'node:test';

import { runIdpProvision } from '../scripts/provision.mjs';
import { runIdpDeploy } from '../scripts/deploy.mjs';

const SCRIPTS_DIR = join(import.meta.dirname, '..', 'scripts');
const PROVISION_PATH = join(SCRIPTS_DIR, 'provision.mjs');
const DEPLOY_PATH = join(SCRIPTS_DIR, 'deploy.mjs');

const TENANT_ID = '11111111-1111-4111-8111-111111111111';
const SUB_ID = '22222222-2222-4222-8222-222222222222';
const AUDIENCE_ID = '33333333-3333-4333-8333-333333333333';
const PLAN_ID = `/subscriptions/${SUB_ID}/resourceGroups/rg-contoso-idp/providers/Microsoft.Web/serverfarms/contoso-plan`;

const COMMON_ARGS = [
  '--tenant-id', TENANT_ID,
  '--subscription-id', SUB_ID,
  '--environment', 'prod',
  '--instance-id', '0',
  '--resource-group', 'rg-contoso-idp',
  '--web-app-name', 'contoso-idp-01',
  '--service-plan-resource-id', PLAN_ID,
  '--relay-resource-group', 'rg-contoso-relay',
  '--relay-web-app-name', 'contoso-relay',
  '--storage-resource-group', 'rg-contoso-relay',
  '--storage-account', 'contosostorage01',
  '--package-container', 'idp-prod-01',
  '--provider-id', 'idp-01',
];

const FORBIDDEN_RE =
  /storage account keys|generate-sas|--account-key|client[_-]secret/i;

function runNode(scriptPath, args) {
  return spawnSync(process.execPath, [scriptPath, ...args], {
    cwd: join(import.meta.dirname, '..'),
    encoding: 'utf8',
    timeout: 30_000,
  });
}

test('idp .mjs scripts contain zero secrets or shell execution', () => {
  for (const filePath of [PROVISION_PATH, DEPLOY_PATH]) {
    const source = readFileSync(filePath, 'utf8');
    assert.doesNotMatch(source, FORBIDDEN_RE, `forbidden pattern in ${filePath}`);
    assert.doesNotMatch(source, /\bshell\s*:\s*true\b|\bexecSync\s*\(/, `shell exec in ${filePath}`);
  }
});

test('idp provision.mjs and deploy.mjs --plan-only run offline via CLI', () => {
  const prov = runNode(PROVISION_PATH, [...COMMON_ARGS, '--plan-only']);
  assert.equal(prov.status, 0, prov.stderr);
  assert.match(prov.stdout, /rg-contoso-idp\/contoso-idp-01/);
  assert.match(prov.stdout, /owning relay rg-contoso-relay\/contoso-relay/);

  const dep = runNode(DEPLOY_PATH, [...COMMON_ARGS, '--audience', AUDIENCE_ID, '--plan-only']);
  assert.equal(dep.status, 0, dep.stderr);
  assert.match(dep.stdout, /caller relay: rg-contoso-relay\/contoso-relay/);
  assert.match(dep.stdout, new RegExp(`tenant=${TENANT_ID}; audience=${AUDIENCE_ID}`));
  assert.match(dep.stdout, /standard Entra RS256 JWT \/ jose JWKS/);
});

test('idp .mjs scripts require every explicit flag and reject ambiguous instance/environment selectors', () => {
  const requiredFlags = [
    '--tenant-id',
    '--subscription-id',
    '--environment',
    '--instance-id',
    '--resource-group',
    '--web-app-name',
    '--service-plan-resource-id',
    '--relay-resource-group',
    '--relay-web-app-name',
    '--storage-resource-group',
    '--storage-account',
    '--package-container',
    '--provider-id',
  ];
  for (const flag of requiredFlags) {
    const idx = COMMON_ARGS.indexOf(flag);
    const trimmed = [...COMMON_ARGS.slice(0, idx), ...COMMON_ARGS.slice(idx + 2), '--plan-only'];
    const res = runNode(PROVISION_PATH, trimmed);
    assert.notEqual(res.status, 0, `expected failure when omitting ${flag}`);
    assert.match(res.stderr, new RegExp(`Missing required option ${flag}`));
  }

  const missingAudience = runNode(DEPLOY_PATH, [...COMMON_ARGS, '--plan-only']);
  assert.notEqual(missingAudience.status, 0);
  assert.match(missingAudience.stderr, /Missing required option --audience/);

  for (const badInstance of ['All', 'Default', '01']) {
    const res = runNode(PROVISION_PATH, [
      ...COMMON_ARGS.map((v, i) => (COMMON_ARGS[i - 1] === '--instance-id' ? badInstance : v)),
      '--plan-only',
    ]);
    assert.notEqual(res.status, 0);
    assert.match(res.stderr, /Invalid instance-id/);
  }
});

test('idp provision.mjs and deploy.mjs reject wrong-tenant subscription before writes', async () => {
  for (const [fn, args] of [
    [runIdpProvision, COMMON_ARGS],
    [runIdpDeploy, [...COMMON_ARGS, '--audience', AUDIENCE_ID]],
  ]) {
    const calls = [];
    await assert.rejects(
      () =>
        fn(args, {
          az: (azArgs) => {
            calls.push(azArgs);
            return '99999999-9999-4999-8999-999999999999';
          },
          log: () => {},
        }),
      /belongs to tenant 99999999-9999-4999-8999-999999999999, expected/,
    );
    assert.equal(calls.length, 1);
  }
});

test('idp provision.mjs and deploy.mjs enforce tenant/storage checks and configure jose auth', async () => {
  const scope = `/subscriptions/${SUB_ID}/resourceGroups/rg-contoso-idp`;
  const siteId = `/subscriptions/${SUB_ID}/resourceGroups/rg-contoso-idp/providers/Microsoft.Web/sites/contoso-idp-01`;
  const storageId = `/subscriptions/${SUB_ID}/resourceGroups/rg-contoso-relay/providers/Microsoft.Storage/storageAccounts/contosostorage01`;

  const provisionAz = (args) => {
    const head = args.slice(0, 3).join(' ');
    if (args[0] === 'account' && args[1] === 'show') return TENANT_ID;
    if (args[0] === 'account' && args[1] === 'set') return '';
    if (head === 'webapp config appsettings') {
      return [
        { name: 'TWIN_ENVIRONMENT', value: 'prod' },
        { name: 'TWIN_INSTANCE_ID', value: '0' },
        { name: 'TWIN_AAD_TENANT_ID', value: TENANT_ID },
        { name: 'TWIN_UAMI_CLIENT_ID', value: 'uami-client-1' },
      ];
    }
    if (head === 'ad sp show') return 'mgmt-oid-1';
    if (head === 'role assignment list') {
      return [{ principalId: 'mgmt-oid-1', roleDefinitionName: 'Contributor', scope }];
    }
    if (head === 'appservice plan show') return { id: PLAN_ID, reserved: true, location: 'East US 2' };
    if (head === 'storage account show') {
      return {
        id: storageId,
        location: 'eastus2',
        allowSharedKeyAccess: false,
        defaultToOAuthAuthentication: true,
        allowBlobPublicAccess: false,
        minimumTlsVersion: 'TLS1_2',
      };
    }
    if (args[0] === 'group' && args[1] === 'exists') return 'true';
    if (args[0] === 'group' && args[1] === 'show') return { location: 'eastus2' };
    if (args[0] === 'resource' && args[1] === 'list') return [];
    if (args[0] === 'webapp' && args[1] === 'create') return '';
    if (args[0] === 'resource' && args[1] === 'show') {
      return {
        id: siteId,
        properties: { serverFarmId: PLAN_ID },
        identity: { principalId: 'idp-principal-1' },
      };
    }
    throw new Error(`Unexpected az call: ${args.join(' ')}`);
  };

  const provSummary = await runIdpProvision(COMMON_ARGS, { az: provisionAz, log: () => {} });
  assert.equal(provSummary.tenantId, TENANT_ID);
  assert.equal(provSummary.providerPrincipalId, 'idp-principal-1');

  const workDir = mkdtempSync(join(tmpdir(), 'twin-idp-deploy-test-'));
  try {
    mkdirSync(join(workDir, 'src'), { recursive: true });
    writeFileSync(join(workDir, 'src', 'index.mjs'), 'console.log("idp");\n');
    writeFileSync(join(workDir, 'package.json'), '{"name":"twin-identity-provider","type":"module"}\n');
    writeFileSync(join(workDir, 'package-lock.json'), '{"lockfileVersion":3}\n');

    const deploySettings = [];
    const fixedUuid = 'abcdef00-1111-4222-8333-444444444444';
    const expectedDepId = fixedUuid.replaceAll('-', '');

    const deployAz = (args) => {
      const head = args.slice(0, 3).join(' ');
      if (args[0] === 'account' && args[1] === 'show') return TENANT_ID;
      if (args[0] === 'account' && args[1] === 'set') return '';
      if (args[0] === 'webapp' && args[1] === 'show') {
        return {
          id: siteId,
          serverFarmId: PLAN_ID,
          location: 'eastus2',
          identity: { principalId: 'idp-principal-1' },
        };
      }
      if (head === 'storage account show') {
        return {
          id: storageId,
          location: 'East US 2',
          allowSharedKeyAccess: false,
          defaultToOAuthAuthentication: true,
          allowBlobPublicAccess: false,
          minimumTlsVersion: 'TLS1_2',
        };
      }
      if (head === 'webapp config appsettings' && args[3] === 'list') {
        return [
          { name: 'TWIN_ENVIRONMENT', value: 'prod' },
          { name: 'TWIN_INSTANCE_ID', value: '0' },
          { name: 'TWIN_AAD_TENANT_ID', value: TENANT_ID },
        ];
      }
      if (head === 'webapp identity show') return 'relay-caller-oid';
      if (head === 'ad sp show') return 'idp-client-id-1';
      if (head === 'storage container create' || head === 'storage blob upload') return '';
      if (head === 'role assignment list') return [{ principalId: 'idp-principal-1' }];
      if (
        head === 'webapp config set' ||
        head === 'webapp log config' ||
        (args[0] === 'webapp' && args[1] === 'restart')
      ) {
        return '';
      }
      if (head === 'webapp config appsettings' && args[3] === 'set') {
        const file = args[args.indexOf('--settings') + 1].slice(1);
        deploySettings.push(...JSON.parse(readFileSync(file, 'utf8')));
        return '';
      }
      throw new Error(`Unexpected az call: ${args.join(' ')}`);
    };

    const health = await runIdpDeploy([...COMMON_ARGS, '--audience', AUDIENCE_ID], {
      az: deployAz,
      rootDir: workDir,
      randomUUID: () => fixedUuid,
      runNpm: () => {},
      runGit: () => '1234567890abcdef1234567890abcdef12345678',
      sleep: async () => {},
      log: () => {},
      healthMaxAttempts: 1,
      healthPollDelayMs: 0,
      fetch: async () => ({
        ok: true,
        json: async () => ({ status: 'ok', authValidator: 'jose', deploymentId: expectedDepId }),
      }),
    });

    assert.equal(health.status, 'ok');
    const depMap = Object.fromEntries(deploySettings.map((s) => [s.name, s.value]));
    assert.equal(depMap.TWIN_IDP_TENANT_ID, TENANT_ID);
    assert.equal(depMap.TWIN_IDP_AUDIENCE, AUDIENCE_ID);
    assert.equal(depMap.TWIN_IDP_CALLER_OID, 'relay-caller-oid');
    assert.equal(depMap.TWIN_IDP_PROVIDER_ID, 'idp-01');
    assert.equal(depMap.TWIN_IDP_SERVICE_CLIENT_ID, 'idp-client-id-1');
    assert.equal(depMap.WEBSITE_RUN_FROM_PACKAGE_BLOB_MI_RESOURCE_ID, 'SystemAssigned');
  } finally {
    rmSync(workDir, { recursive: true, force: true });
  }
});
