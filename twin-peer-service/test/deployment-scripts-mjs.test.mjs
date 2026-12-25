// Copyright (c) Microsoft Corporation.
// Licensed under the MIT License.

import assert from 'node:assert/strict';
import { spawnSync } from 'node:child_process';
import { mkdirSync, mkdtempSync, readFileSync, rmSync, writeFileSync } from 'node:fs';
import { tmpdir } from 'node:os';
import { join } from 'node:path';
import test from 'node:test';

import { runPeerProvision } from '../scripts/provision.mjs';
import {
  resolvePeerBuildSha,
  resolveSendOwnerOidSetting,
  runPeerDeploy,
} from '../scripts/deploy.mjs';

const SCRIPTS_DIR = join(import.meta.dirname, '..', 'scripts');
const PROVISION_PATH = join(SCRIPTS_DIR, 'provision.mjs');
const DEPLOY_PATH = join(SCRIPTS_DIR, 'deploy.mjs');

const SUB_ID = '11111111-1111-4111-8111-111111111111';
const TENANT_ID = '22222222-2222-4222-8222-222222222222';
const RELAY_OID = '33333333-3333-4333-8333-333333333333';
const PEER_PRINCIPAL_ID = '44444444-4444-4444-8444-444444444444';
const PLAN_ID = `/subscriptions/${SUB_ID}/resourceGroups/rg-contoso-peer/providers/Microsoft.Web/serverfarms/contoso-peer-plan`;

const COMMON_ARGS = [
  '--subscription-id', SUB_ID,
  '--tenant-id', TENANT_ID,
  '--region', 'eastus2',
  '--resource-group', 'rg-contoso-peer',
  '--web-app-name', 'contoso-peer-service',
  '--service-plan-resource-id', PLAN_ID,
  '--storage-resource-group', 'rg-contoso-peer',
  '--storage-account', 'contosopeerst01',
  '--package-container', 'peer-package',
  '--workspace-name', 'contoso-peer-ws',
  '--app-insights-name', 'contoso-peer-ai',
  '--relay-principal-oids', RELAY_OID,
  '--relay-origins', 'https://contoso-relay.azurewebsites.net',
  '--relay-bindings-json', JSON.stringify({ [RELAY_OID]: ['https://contoso-relay.azurewebsites.net'] }),
  '--peer-origin', 'https://contoso-peer-service.azurewebsites.net',
  '--peer-audience', 'api://peer',
  '--relay-audience', 'api://relay',
  '--table-prefix', 'TwinPeer',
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

test('peer .mjs scripts contain zero secrets or shell execution', () => {
  for (const filePath of [PROVISION_PATH, DEPLOY_PATH]) {
    const source = readFileSync(filePath, 'utf8');
    assert.doesNotMatch(source, FORBIDDEN_RE, `forbidden pattern in ${filePath}`);
    assert.doesNotMatch(source, /\bshell\s*:\s*true\b|\bexecSync\s*\(/, `shell exec in ${filePath}`);
  }
});

test('peer provision.mjs and deploy.mjs --plan-only run offline via CLI', () => {
  const prov = runNode(PROVISION_PATH, [...COMMON_ARGS, '--plan-only']);
  assert.equal(prov.status, 0, prov.stderr);
  assert.match(prov.stdout, /rg-contoso-peer\/contoso-peer-service/);
  assert.match(prov.stdout, /Token-only:/);

  const dep = runNode(DEPLOY_PATH, [
    ...COMMON_ARGS,
    '--peer-principal-id', PEER_PRINCIPAL_ID,
    '--plan-only',
  ]);
  assert.equal(dep.status, 0, dep.stderr);
  assert.match(dep.stdout, /Run From Package:/);
  assert.match(dep.stdout, new RegExp(`principal=${PEER_PRINCIPAL_ID}`));
  assert.match(dep.stdout, /PEER_SEND_OWNER_OID defaults to false/);
});

test('peer .mjs scripts validate required targets and reject non-origin URLs or mismatched peer-origin', () => {
  const removeFlag = (args, flag) => {
    const idx = args.indexOf(flag);
    return [...args.slice(0, idx), ...args.slice(idx + 2)];
  };

  for (const [scriptPath, args, expected] of [
    [PROVISION_PATH, [...removeFlag(COMMON_ARGS, '--storage-account'), '--plan-only'], /Missing required option --storage-account/],
    [DEPLOY_PATH, [...removeFlag(COMMON_ARGS, '--workspace-name'), '--peer-principal-id', PEER_PRINCIPAL_ID, '--plan-only'], /Missing required option --workspace-name/],
    [
      PROVISION_PATH,
      [
        ...COMMON_ARGS.map((v) =>
          v === 'https://contoso-relay.azurewebsites.net'
            ? 'https://contoso-relay.azurewebsites.net/path'
            : v,
        ),
        '--plan-only',
      ],
      /must be an HTTPS origin only/,
    ],
    [
      PROVISION_PATH,
      [
        ...COMMON_ARGS.map((v) =>
          v === 'https://contoso-peer-service.azurewebsites.net'
            ? 'https://other-peer.azurewebsites.net'
            : v,
        ),
        '--plan-only',
      ],
      /peer-origin must exactly match/,
    ],
  ]) {
    const res = runNode(scriptPath, args);
    assert.notEqual(res.status, 0);
    assert.match(res.stderr + res.stdout, expected);
  }
});

test('resolveSendOwnerOidSetting and resolvePeerBuildSha enforce strict defaults and git SHA', () => {
  assert.equal(resolveSendOwnerOidSetting([]), 'false');
  assert.equal(resolveSendOwnerOidSetting([{ name: 'PEER_SEND_OWNER_OID', value: 'false' }]), 'false');
  assert.equal(resolveSendOwnerOidSetting([{ name: 'PEER_SEND_OWNER_OID', value: 'true' }]), 'true');
  assert.throws(
    () => resolveSendOwnerOidSetting([{ name: 'PEER_SEND_OWNER_OID', value: 'invalid' }]),
    /must be true or false/,
  );

  const sha = '1234567890abcdef1234567890abcdef12345678';
  assert.equal(resolvePeerBuildSha('/tmp', () => sha), sha);
  assert.throws(() => resolvePeerBuildSha('/tmp', () => 'unknown'), /exact Git source revision/);
  assert.throws(() => resolvePeerBuildSha('/tmp', () => null), /exact Git source revision/);
});

test('peer provision.mjs and deploy.mjs reject wrong-tenant subscription before writes', async () => {
  for (const [fn, args] of [
    [runPeerProvision, COMMON_ARGS],
    [runPeerDeploy, [...COMMON_ARGS, '--peer-principal-id', PEER_PRINCIPAL_ID]],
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

test('peer provision.mjs and deploy.mjs configure OAuth storage and standard Entra JWT', async () => {
  const provisionSettings = [];
  const provisionAz = (args) => {
    const head = args.slice(0, 3).join(' ');
    if (args[0] === 'account' && args[1] === 'show') return TENANT_ID;
    if (args[0] === 'account' && args[1] === 'set') return '';
    if (args[0] === 'group' && args[1] === 'show') return { id: '/rg' };
    if (head === 'appservice plan show') return { id: PLAN_ID, reserved: true, location: 'eastus2' };
    if (args[0] === 'resource' && args[1] === 'list') return [];
    if (head === 'storage account create' || (args[0] === 'resource' && args[1] === 'update')) return '';
    if (head === 'storage account show') {
      return {
        id: `/subscriptions/${SUB_ID}/resourceGroups/rg-contoso-peer/providers/Microsoft.Storage/storageAccounts/contosopeerst01`,
        allowSharedKeyAccess: false,
        defaultToOAuthAuthentication: true,
        allowBlobPublicAccess: false,
        minimumTlsVersion: 'TLS1_2',
        primaryEndpoints: { table: 'https://contosopeerst01.table.core.windows.net' },
      };
    }
    if (head === 'monitor log-analytics workspace' && args[3] === 'create') return '';
    if (head === 'monitor log-analytics workspace' && args[3] === 'show') {
      return `/subscriptions/${SUB_ID}/resourceGroups/rg-contoso-peer/providers/Microsoft.OperationalInsights/workspaces/contoso-peer-ws`;
    }
    if (head === 'monitor app-insights component' && args[3] === 'create') return '';
    if (head === 'monitor app-insights component' && args[3] === 'show') {
      return {
        id: `/subscriptions/${SUB_ID}/resourceGroups/rg-contoso-peer/providers/Microsoft.Insights/components/contoso-peer-ai`,
        workspaceResourceId: `/subscriptions/${SUB_ID}/resourceGroups/rg-contoso-peer/providers/Microsoft.OperationalInsights/workspaces/contoso-peer-ws`,
        connectionString: 'InstrumentationKey=00000000-0000-0000-0000-000000000000',
      };
    }
    if (args[0] === 'webapp' && args[1] === 'create') return '';
    if (args[0] === 'webapp' && args[1] === 'show') {
      return {
        id: `/subscriptions/${SUB_ID}/resourceGroups/rg-contoso-peer/providers/Microsoft.Web/sites/contoso-peer-service`,
        serverFarmId: PLAN_ID,
        identity: { principalId: PEER_PRINCIPAL_ID },
      };
    }
    if (head === 'role assignment list') return [];
    if (head === 'role assignment create') return '';
    if (head === 'ad signed-in-user show') return 'op-oid';
    if (head === 'webapp config set') return '';
    if (head === 'webapp config appsettings') {
      const file = args[args.indexOf('--settings') + 1].slice(1);
      provisionSettings.push(...JSON.parse(readFileSync(file, 'utf8')));
      return '';
    }
    throw new Error(`Unexpected az call: ${args.join(' ')}`);
  };

  const provSummary = await runPeerProvision(COMMON_ARGS, { az: provisionAz, log: () => {} });
  assert.equal(provSummary.principalId, PEER_PRINCIPAL_ID);
  const provMap = Object.fromEntries(provisionSettings.map((s) => [s.name, s.value]));
  assert.equal(provMap.PEER_AAD_TENANT_ID, TENANT_ID);
  assert.equal(provMap.PEER_AAD_AUDIENCE, 'api://peer');

  const workDir = mkdtempSync(join(tmpdir(), 'twin-peer-deploy-test-'));
  try {
    mkdirSync(join(workDir, 'dist'), { recursive: true });
    writeFileSync(join(workDir, 'dist', 'index.js'), 'console.log("peer");\n');
    writeFileSync(join(workDir, 'package.json'), '{"name":"twin-peer-service","type":"module"}\n');
    writeFileSync(join(workDir, 'package-lock.json'), '{"lockfileVersion":3}\n');

    const deploySettings = [];
    const fixedUuid = '12345678-1234-4123-8123-1234567890ab';
    const expectedDepId = fixedUuid.replaceAll('-', '');

    const deployAz = (args) => {
      const head = args.slice(0, 3).join(' ');
      if (args[0] === 'account' && args[1] === 'show') return TENANT_ID;
      if (args[0] === 'account' && args[1] === 'set') return '';
      if (args[0] === 'webapp' && args[1] === 'show') {
        return {
          id: `/subscriptions/${SUB_ID}/resourceGroups/rg-contoso-peer/providers/Microsoft.Web/sites/contoso-peer-service`,
          serverFarmId: PLAN_ID,
          location: 'East US 2',
          identity: { principalId: PEER_PRINCIPAL_ID },
        };
      }
      if (head === 'webapp config appsettings' && args[3] === 'list') {
        return [{ name: 'PEER_SEND_OWNER_OID', value: 'true' }];
      }
      if (head === 'storage account show') {
        return {
          id: `/subscriptions/${SUB_ID}/resourceGroups/rg-contoso-peer/providers/Microsoft.Storage/storageAccounts/contosopeerst01`,
          location: 'eastus2',
          allowSharedKeyAccess: false,
          defaultToOAuthAuthentication: true,
          allowBlobPublicAccess: false,
          minimumTlsVersion: 'TLS1_2',
          primaryEndpoints: { table: 'https://contosopeerst01.table.core.windows.net' },
        };
      }
      if (head === 'monitor log-analytics workspace') {
        return `/subscriptions/${SUB_ID}/resourceGroups/rg-contoso-peer/providers/Microsoft.OperationalInsights/workspaces/contoso-peer-ws`;
      }
      if (head === 'monitor app-insights component') {
        return {
          id: `/subscriptions/${SUB_ID}/resourceGroups/rg-contoso-peer/providers/Microsoft.Insights/components/contoso-peer-ai`,
          workspaceResourceId: `/subscriptions/${SUB_ID}/resourceGroups/rg-contoso-peer/providers/Microsoft.OperationalInsights/workspaces/contoso-peer-ws`,
          connectionString: 'InstrumentationKey=00000000-0000-0000-0000-000000000000',
        };
      }
      if (head === 'storage container create' || head === 'storage blob upload') return '';
      if (head === 'role assignment list') return [{ principalId: PEER_PRINCIPAL_ID }];
      if (head === 'webapp config set') return '';
      if (head === 'webapp config appsettings' && args[3] === 'set') {
        const file = args[args.indexOf('--settings') + 1].slice(1);
        deploySettings.push(...JSON.parse(readFileSync(file, 'utf8')));
        return '';
      }
      throw new Error(`Unexpected az call: ${args.join(' ')}`);
    };

    let healthChecks = 0;
    const health = await runPeerDeploy(
      [...COMMON_ARGS, '--peer-principal-id', PEER_PRINCIPAL_ID, '--skip-build'],
      {
        az: deployAz,
        rootDir: workDir,
        randomUUID: () => fixedUuid,
        runNpm: () => {},
        runGit: () => '1234567890abcdef1234567890abcdef12345678',
        sleep: async () => {},
        log: () => {},
        healthMaxAttempts: 2,
        healthPollDelayMs: 0,
        fetch: async () => {
          healthChecks += 1;
          return {
            ok: true,
            json: async () => ({
              status: 'ok',
              authValidator: 'jose',
              deploymentId: expectedDepId,
              workers: {
                retry: { ready: healthChecks >= 2, healthy: true },
                task: { ready: healthChecks >= 2, healthy: true },
              },
            }),
          };
        },
      },
    );

    assert.equal(health.status, 'ok');
    assert.equal(healthChecks, 2);
    const depMap = Object.fromEntries(deploySettings.map((s) => [s.name, s.value]));
    assert.equal(depMap.WEBSITE_RUN_FROM_PACKAGE_BLOB_MI_RESOURCE_ID, 'SystemAssigned');
    assert.equal(depMap.PEER_SEND_OWNER_OID, 'true');
    assert.equal(depMap.PEER_AAD_TENANT_ID, TENANT_ID);
  } finally {
    rmSync(workDir, { recursive: true, force: true });
  }
});
