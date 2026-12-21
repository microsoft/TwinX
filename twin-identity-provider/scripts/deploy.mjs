#!/usr/bin/env node
// Copyright (c) Microsoft Corporation.
// Licensed under the MIT License.

// twin-identity-provider/scripts/deploy.mjs
//
// Cross-platform (Windows/macOS/Linux) fully parameterized, token-only
// Run-From-Package deployment for twin-identity-provider using standard Entra
// RS256 JWT / jose JWKS authentication (zero hardcoded defaults, zero secrets/keys/SAS).

import { randomUUID } from 'node:crypto';
import { copyFileSync, cpSync, mkdirSync, rmSync, writeFileSync } from 'node:fs';
import { dirname, join } from 'node:path';
import { fileURLToPath } from 'node:url';
import {
  assertGuid,
  createAzRunner,
  createZipArchive,
  defaultSleep,
  isMainModule,
  normalizeLocation,
  parseCli,
  requireFlag,
  runGit,
  runNpm,
  verifySubscriptionTenant,
  withTempJsonFile,
} from '../../scripts/azure-deploy-common.mjs';
import { parseIdpCommonArgs } from './provision.mjs';

const __dirname = dirname(fileURLToPath(import.meta.url));
const IDP_ROOT = join(__dirname, '..');
const GIT_SHA40_RE = /^[0-9a-f]{40}$/;

export const USAGE = `Usage: node twin-identity-provider/scripts/deploy.mjs [options]

All target options are required (zero hardcoded defaults):
  --tenant-id <guid>                 Target Microsoft Entra tenant ID
  --subscription-id <guid>           Target Azure subscription ID in --tenant-id
  --environment <test|prod>          Owning relay TWIN_ENVIRONMENT label
  --instance-id <n>                  Owning relay TWIN_INSTANCE_ID (canonical non-negative integer)
  --audience <guid>                  Entra audience GUID accepted by this Identity Provider
  --resource-group <name>            Resource Group of the provider Web App
  --web-app-name <name>              Target provider Web App name
  --service-plan-resource-id <id>    Exact ARM resource ID of the Linux App Service Plan
  --relay-resource-group <name>      Resource Group of the owning Twin Relay Web App
  --relay-web-app-name <name>        Owning Twin Relay Web App name
  --storage-resource-group <name>    Resource Group of the OAuth-only package Storage Account
  --storage-account <name>           Existing OAuth-only Storage Account name
  --package-container <name>         Blob container for provider Run-From-Package zips
  --provider-id <id>                 Provider identifier (e.g. idp-01)

Optional options:
  --plan-only                        Print exact plan and exit without calling az
  -h, --help                         Show this help`;

const CLI_OPTIONS = {
  'tenant-id': { type: 'string' },
  'subscription-id': { type: 'string' },
  environment: { type: 'string' },
  'instance-id': { type: 'string' },
  audience: { type: 'string' },
  'resource-group': { type: 'string' },
  'web-app-name': { type: 'string' },
  'service-plan-resource-id': { type: 'string' },
  'relay-resource-group': { type: 'string' },
  'relay-web-app-name': { type: 'string' },
  'storage-resource-group': { type: 'string' },
  'storage-account': { type: 'string' },
  'package-container': { type: 'string' },
  'provider-id': { type: 'string' },
  'plan-only': { type: 'boolean', default: false },
};

export function parseIdpDeployArgs(argv) {
  const raw = parseCli(argv, CLI_OPTIONS, USAGE);
  if (raw.help) return { help: true };
  const common = parseIdpCommonArgs(raw);
  const audience = assertGuid(requireFlag(raw, 'audience', 'audience'), 'audience');
  return { help: false, ...common, audience };
}

function getSetting(settings, name) {
  return settings.find((entry) => entry?.name === name)?.value;
}

export async function runIdpDeploy(argv, deps = {}) {
  const log = deps.log ?? console.log;
  const sleep = deps.sleep ?? defaultSleep;
  const fetchImpl = deps.fetch ?? globalThis.fetch;
  const rootDir = deps.rootDir ?? IDP_ROOT;
  const npmRunner = deps.runNpm ?? runNpm;
  const gitRunner = deps.runGit ?? runGit;
  const zipBuilder = deps.createZipArchive ?? createZipArchive;

  const opts = parseIdpDeployArgs(argv);
  if (opts.help) {
    log(USAGE);
    return { help: true };
  }

  log(
    `Provider-only target: ${opts.environment}/${opts.instanceId} ${opts.resourceGroup}/${opts.webAppName}; caller relay: ${opts.relayResourceGroup}/${opts.relayWebAppName}`,
  );
  log(
    `Exact Plan/provider/storage: ${opts.servicePlanResourceId}; ${opts.providerId}; ${opts.storageResourceGroup}/${opts.storageAccount}/${opts.packageContainer}`,
  );
  log(
    `AAD: tenant=${opts.tenantId}; audience=${opts.audience} (standard Entra RS256 JWT / jose JWKS).`,
  );
  log('No relay deployment, Plan creation/scaling, bot migration or default-provider changes.');

  if (opts.planOnly) {
    return { planOnly: true, config: opts };
  }

  const az = deps.az ?? createAzRunner();
  const healthPollDelayMs = deps.healthPollDelayMs ?? 5_000;
  const healthMaxAttempts = deps.healthMaxAttempts ?? 60;

  verifySubscriptionTenant(az, opts.subscriptionId, opts.tenantId);

  const target = az(
    ['webapp', 'show', '-g', opts.resourceGroup, '-n', opts.webAppName, '-o', 'json'],
    { json: true },
  );
  const expectedTargetId = `/subscriptions/${opts.subscriptionId}/resourceGroups/${opts.resourceGroup}/providers/Microsoft.Web/sites/${opts.webAppName}`;
  const targetPlanId = String(target?.serverFarmId || target?.appServicePlanId || '');
  if (
    String(target?.id ?? '').toLowerCase() !== expectedTargetId.toLowerCase() ||
    targetPlanId.toLowerCase() !== opts.servicePlanResourceId.toLowerCase()
  ) {
    throw new Error('Provider App Service or Plan mismatch');
  }

  const account = az(
    [
      'storage',
      'account',
      'show',
      '-g',
      opts.storageResourceGroup,
      '-n',
      opts.storageAccount,
      '-o',
      'json',
    ],
    { json: true },
  );
  const expectedStorageSuffix = `/resourceGroups/${opts.storageResourceGroup}/providers/Microsoft.Storage/storageAccounts/${opts.storageAccount}`;
  if (
    !String(account?.id ?? '')
      .toLowerCase()
      .endsWith(expectedStorageSuffix.toLowerCase()) ||
    account.allowSharedKeyAccess !== false ||
    account.defaultToOAuthAuthentication !== true ||
    account.allowBlobPublicAccess !== false ||
    account.minimumTlsVersion !== 'TLS1_2'
  ) {
    throw new Error('Exact package storage mismatch or unsafe storage configuration');
  }
  if (normalizeLocation(target.location) !== normalizeLocation(account.location)) {
    throw new Error('Package region mismatch');
  }

  const relaySettings =
    az(
      [
        'webapp',
        'config',
        'appsettings',
        'list',
        '-g',
        opts.relayResourceGroup,
        '-n',
        opts.relayWebAppName,
        '-o',
        'json',
      ],
      { json: true },
    ) ?? [];
  const relayEnvironment = getSetting(relaySettings, 'TWIN_ENVIRONMENT');
  const relayInstance = getSetting(relaySettings, 'TWIN_INSTANCE_ID') || '0';
  if (relayEnvironment !== opts.environment || relayInstance !== opts.instanceId) {
    throw new Error('Selected relay environment/instance mismatch');
  }
  const relayTenant = getSetting(relaySettings, 'TWIN_AAD_TENANT_ID');
  if (relayTenant && relayTenant.toLowerCase() !== opts.tenantId.toLowerCase()) {
    throw new Error(
      `Selected relay TWIN_AAD_TENANT_ID=${relayTenant} does not match --tenant-id ${opts.tenantId}`,
    );
  }

  const callerOid = az([
    'webapp',
    'identity',
    'show',
    '-g',
    opts.relayResourceGroup,
    '-n',
    opts.relayWebAppName,
    '--query',
    'principalId',
    '-o',
    'tsv',
  ]);
  const providerPrincipalId = target?.identity?.principalId;
  if (!callerOid || !providerPrincipalId) {
    throw new Error('Missing managed identity on owning relay or provider Web App');
  }
  const serviceClientId = az([
    'ad',
    'sp',
    'show',
    '--id',
    providerPrincipalId,
    '--query',
    'appId',
    '-o',
    'tsv',
  ]);
  if (!serviceClientId) {
    throw new Error('Cannot resolve provider service identity client ID');
  }

  const buildSha = gitRunner(['rev-parse', 'HEAD'], { cwd: rootDir, allowFailure: true });
  if (!buildSha || !GIT_SHA40_RE.test(buildSha)) {
    throw new Error('Provider deployment requires an exact Git source revision');
  }

  const deploymentId = (deps.randomUUID ?? randomUUID)().replaceAll('-', '');
  const stageDir = join(rootDir, '.deploy', deploymentId);
  mkdirSync(stageDir, { recursive: true });
  cpSync(join(rootDir, 'src'), join(stageDir, 'src'), { recursive: true });
  copyFileSync(join(rootDir, 'package.json'), join(stageDir, 'package.json'));
  copyFileSync(join(rootDir, 'package-lock.json'), join(stageDir, 'package-lock.json'));
  npmRunner(['ci', '--omit=dev', '--ignore-scripts', '--prefix', stageDir], { cwd: rootDir });
  writeFileSync(
    join(stageDir, 'deploy-marker.json'),
    JSON.stringify({ deploymentId, buildSha, builtAt: new Date().toISOString() }, null, 2),
    'utf8',
  );

  const zipPath = `${stageDir}.zip`;
  zipBuilder([{ dir: stageDir }], zipPath);

  az([
    'storage',
    'container',
    'create',
    '--account-name',
    opts.storageAccount,
    '--auth-mode',
    'login',
    '-n',
    opts.packageContainer,
    '-o',
    'none',
  ]);
  const containerScope = `${account.id}/blobServices/default/containers/${opts.packageContainer}`;
  const readerAssignments =
    az(
      [
        'role',
        'assignment',
        'list',
        '--scope',
        containerScope,
        '--include-inherited',
        '--role',
        'Storage Blob Data Reader',
        '-o',
        'json',
      ],
      { json: true },
    ) ?? [];
  const hasReader = readerAssignments.some(
    (entry) =>
      String(entry?.principalId ?? '').toLowerCase() === providerPrincipalId.toLowerCase(),
  );
  if (!hasReader) {
    az([
      'role',
      'assignment',
      'create',
      '--assignee-object-id',
      providerPrincipalId,
      '--assignee-principal-type',
      'ServicePrincipal',
      '--role',
      'Storage Blob Data Reader',
      '--scope',
      containerScope,
      '-o',
      'none',
    ]);
  }

  az([
    'storage',
    'blob',
    'upload',
    '--account-name',
    opts.storageAccount,
    '--auth-mode',
    'login',
    '-c',
    opts.packageContainer,
    '-n',
    `${deploymentId}.zip`,
    '-f',
    zipPath,
    '--overwrite',
    '-o',
    'none',
  ]);
  const packageUrl = `https://${opts.storageAccount}.blob.core.windows.net/${opts.packageContainer}/${deploymentId}.zip`;

  az([
    'webapp',
    'config',
    'set',
    '-g',
    opts.resourceGroup,
    '-n',
    opts.webAppName,
    '--startup-file',
    'node src/index.mjs',
    '--always-on',
    'true',
    '--min-tls-version',
    '1.2',
    '--ftps-state',
    'Disabled',
    '-o',
    'none',
  ]);

  const appSettings = [
    { name: 'WEBSITE_RUN_FROM_PACKAGE', value: packageUrl },
    { name: 'WEBSITE_RUN_FROM_PACKAGE_BLOB_MI_RESOURCE_ID', value: 'SystemAssigned' },
    { name: 'SCM_DO_BUILD_DURING_DEPLOYMENT', value: 'false' },
    { name: 'ENABLE_ORYX_BUILD', value: 'false' },
    { name: 'NODE_ENV', value: 'production' },
    { name: 'TWIN_ENVIRONMENT', value: opts.environment },
    { name: 'TWIN_INSTANCE_ID', value: opts.instanceId },
    { name: 'TWIN_IDP_TENANT_ID', value: opts.tenantId },
    { name: 'TWIN_IDP_AUDIENCE', value: opts.audience },
    { name: 'TWIN_IDP_CALLER_OID', value: callerOid },
    { name: 'TWIN_IDP_PROVIDER_ID', value: opts.providerId },
    { name: 'TWIN_IDP_SERVICE_CLIENT_ID', value: serviceClientId },
  ];
  await withTempJsonFile('twin-idp-deploy-settings', appSettings, (settingsFile) => {
    az([
      'webapp',
      'config',
      'appsettings',
      'set',
      '-g',
      opts.resourceGroup,
      '-n',
      opts.webAppName,
      '--settings',
      `@${settingsFile}`,
      '-o',
      'none',
    ]);
  });

  az([
    'webapp',
    'log',
    'config',
    '-g',
    opts.resourceGroup,
    '-n',
    opts.webAppName,
    '--application-logging',
    'filesystem',
    '--docker-container-logging',
    'filesystem',
    '--level',
    'information',
    '--web-server-logging',
    'filesystem',
    '-o',
    'none',
  ]);
  az(['webapp', 'restart', '-g', opts.resourceGroup, '-n', opts.webAppName, '-o', 'none']);

  const healthUrl = `https://${opts.webAppName}.azurewebsites.net/api/health`;
  for (let i = 0; i < healthMaxAttempts; i++) {
    try {
      const res = await fetchImpl(healthUrl, { signal: AbortSignal.timeout(10_000) });
      if (res.ok) {
        const health = await res.json();
        if (health.status === 'ok' && health.deploymentId === deploymentId) {
          rmSync(stageDir, { recursive: true, force: true });
          rmSync(zipPath, { force: true });
          log(JSON.stringify(health, null, 2));
          return health;
        }
      }
    } catch (err) {
      log(`Waiting for provider startup: ${err instanceof Error ? err.message : String(err)}`);
    }
    if (i + 1 < healthMaxAttempts) await sleep(healthPollDelayMs);
  }

  throw new Error(
    `Provider deployment ${deploymentId} did not become healthy; package retained at ${zipPath}`,
  );
}

if (isMainModule(import.meta.url)) {
  runIdpDeploy(process.argv.slice(2)).catch((err) => {
    console.error(err instanceof Error ? err.message : String(err));
    process.exit(1);
  });
}
