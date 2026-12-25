#!/usr/bin/env node
// Copyright (c) Microsoft Corporation.
// Licensed under the MIT License.

// twin-peer-service/scripts/deploy.mjs
//
// Cross-platform (Windows/macOS/Linux) token-only Run-From-Package deployment
// for twin-peer-service using standard Entra RS256 JWT / jose JWKS
// authentication (zero secrets/keys/SAS).

import { randomUUID } from 'node:crypto';
import { copyFileSync, cpSync, mkdirSync, rmSync, writeFileSync } from 'node:fs';
import { dirname, join } from 'node:path';
import { fileURLToPath } from 'node:url';
import {
  assertContainerName,
  assertGuid,
  assertHttpsOrigin,
  assertResourceName,
  assertServicePlanId,
  assertStorageAccount,
  assertWebAppName,
  createAzRunner,
  createZipArchive,
  defaultSleep,
  isMainModule,
  normalizeLocation,
  parseCli,
  requireFlag,
  runGit,
  runNpm,
  splitCsvValues,
  verifySubscriptionTenant,
  withTempJsonFile,
} from '../../scripts/azure-deploy-common.mjs';
import { validateRelayBindings } from './provision.mjs';

const __dirname = dirname(fileURLToPath(import.meta.url));
const PEER_ROOT = join(__dirname, '..');
const TABLE_PREFIX_RE = /^[A-Za-z][A-Za-z0-9]{2,40}$/;
const GIT_SHA40_RE = /^[0-9a-f]{40}$/;

export const USAGE = `Usage: node twin-peer-service/scripts/deploy.mjs [options]

Required options:
  --tenant-id <guid>                 Target Microsoft Entra tenant ID
  --subscription-id <guid>           Target Azure subscription ID in --tenant-id
  --region <region>                  Azure region matching the Peer app and storage
  --resource-group <name>            Resource Group of the Peer Web App and monitoring
  --web-app-name <name>              Target Peer Web App name
  --service-plan-resource-id <id>    Exact ARM resource ID of the Linux App Service Plan
  --storage-resource-group <name>    Resource Group of the package/table Storage Account
  --storage-account <name>           OAuth-only Storage Account name
  --package-container <name>         Blob container for Run-From-Package zips
  --workspace-name <name>            Log Analytics workspace name
  --app-insights-name <name>         Application Insights component name
  --peer-principal-id <guid>         Expected System-Assigned Identity principalId of Peer Web App
  --relay-principal-oids <csv>       Allowed Relay managed identity OID(s) (repeatable or CSV)
  --relay-origins <csv>              Allowed Relay HTTPS origin(s) (repeatable or CSV)
  --peer-origin <https-origin>       Must match https://<web-app-name>.azurewebsites.net
  --peer-audience <uri-or-guid>      Entra audience accepted by this Peer Service
  --relay-audience <uri-or-guid>     Entra audience requested when calling Relays
  --table-prefix <prefix>            Azure Table prefix (3-41 alnum starting with letter)

Optional options:
  --relay-bindings-json <json>       JSON mapping each Relay OID to origin(s) (required for multiple)
  --legacy-relay-oids <csv>          Optional legacy Relay OIDs
  --skip-build                       Skip 'npm run build'
  --plan-only                        Print exact plan and exit without calling az
  -h, --help                         Show this help`;

const CLI_OPTIONS = {
  'tenant-id': { type: 'string' },
  'subscription-id': { type: 'string' },
  region: { type: 'string' },
  'resource-group': { type: 'string' },
  'web-app-name': { type: 'string' },
  'service-plan-resource-id': { type: 'string' },
  'storage-resource-group': { type: 'string' },
  'storage-account': { type: 'string' },
  'package-container': { type: 'string' },
  'workspace-name': { type: 'string' },
  'app-insights-name': { type: 'string' },
  'peer-principal-id': { type: 'string' },
  'relay-principal-oids': { type: 'string', multiple: true },
  'relay-origins': { type: 'string', multiple: true },
  'relay-bindings-json': { type: 'string', default: '' },
  'legacy-relay-oids': { type: 'string', multiple: true },
  'peer-origin': { type: 'string' },
  'peer-audience': { type: 'string' },
  'relay-audience': { type: 'string' },
  'table-prefix': { type: 'string' },
  'skip-build': { type: 'boolean', default: false },
  'plan-only': { type: 'boolean', default: false },
};

export function resolveSendOwnerOidSetting(settings) {
  const matches = (settings ?? []).filter((entry) => entry?.name === 'PEER_SEND_OWNER_OID');
  if (matches.length === 0) return 'false';
  if (matches.length > 1) throw new Error('Duplicate PEER_SEND_OWNER_OID app setting');
  const value = String(matches[0].value ?? '').trim().toLowerCase();
  if (value !== 'true' && value !== 'false') {
    throw new Error('PEER_SEND_OWNER_OID must be true or false');
  }
  return value;
}

export function resolvePeerBuildSha(rootDir, gitRunner = runGit) {
  const sha = gitRunner(['rev-parse', 'HEAD'], { cwd: rootDir, allowFailure: true });
  if (!sha || !GIT_SHA40_RE.test(sha)) {
    throw new Error('Peer deployment requires an exact Git source revision');
  }
  return sha;
}

export function parsePeerDeployArgs(argv) {
  const raw = parseCli(argv, CLI_OPTIONS, USAGE);
  if (raw.help) return { help: true };

  const tenantId = assertGuid(requireFlag(raw, 'tenant-id', 'tenant-id'), 'tenant-id');
  const subscriptionId = assertGuid(
    requireFlag(raw, 'subscription-id', 'subscription-id'),
    'subscription-id',
  );
  const region = assertResourceName(requireFlag(raw, 'region', 'region'), 'region', 2);
  const resourceGroup = assertResourceName(
    requireFlag(raw, 'resource-group', 'resource-group'),
    'resource-group',
    2,
  );
  const webAppName = assertWebAppName(
    requireFlag(raw, 'web-app-name', 'web-app-name'),
    'web-app-name',
  );
  const servicePlanResourceId = assertServicePlanId(
    requireFlag(raw, 'service-plan-resource-id', 'service-plan-resource-id'),
    subscriptionId,
  );
  const storageResourceGroup = assertResourceName(
    requireFlag(raw, 'storage-resource-group', 'storage-resource-group'),
    'storage-resource-group',
    2,
  );
  const storageAccount = assertStorageAccount(
    requireFlag(raw, 'storage-account', 'storage-account'),
  );
  const packageContainer = assertContainerName(
    requireFlag(raw, 'package-container', 'package-container'),
  );
  const workspaceName = assertResourceName(
    requireFlag(raw, 'workspace-name', 'workspace-name'),
    'workspace-name',
    2,
  );
  const appInsightsName = assertResourceName(
    requireFlag(raw, 'app-insights-name', 'app-insights-name'),
    'app-insights-name',
    2,
  );
  const peerPrincipalId = assertGuid(
    requireFlag(raw, 'peer-principal-id', 'peer-principal-id'),
    'peer-principal-id',
  );

  const rawOids = splitCsvValues(requireFlag(raw, 'relay-principal-oids', 'relay-principal-oids'));
  if (rawOids.length === 0) {
    throw new Error('relay-principal-oids must contain at least one GUID');
  }
  const relayPrincipalOids = [
    ...new Set(rawOids.map((oid) => assertGuid(oid, 'relay-principal-oids').toLowerCase())),
  ];

  const rawOrigins = splitCsvValues(requireFlag(raw, 'relay-origins', 'relay-origins'));
  if (rawOrigins.length === 0) {
    throw new Error('relay-origins must contain at least one HTTPS origin');
  }
  const relayOrigins = [
    ...new Set(rawOrigins.map((origin) => assertHttpsOrigin(origin, 'relay-origins'))),
  ];

  const relayBindingsJson = String(raw['relay-bindings-json'] ?? '').trim();
  if ((relayPrincipalOids.length > 1 || relayOrigins.length > 1) && !relayBindingsJson) {
    throw new Error('relay-bindings-json is required for multiple relay principals or origins');
  }
  let relayBindingsB64 = '';
  if (relayBindingsJson) {
    relayBindingsB64 = validateRelayBindings(
      relayBindingsJson,
      relayPrincipalOids,
      relayOrigins,
    ).bindingsB64;
  }

  const legacyRelayOids = [
    ...new Set(
      splitCsvValues(raw['legacy-relay-oids']).map((oid) =>
        assertGuid(oid, 'legacy-relay-oids').toLowerCase(),
      ),
    ),
  ];

  const peerOrigin = assertHttpsOrigin(requireFlag(raw, 'peer-origin', 'peer-origin'), 'peer-origin');
  const expectedPeerOrigin = `https://${webAppName}.azurewebsites.net`;
  if (peerOrigin.toLowerCase() !== expectedPeerOrigin.toLowerCase()) {
    throw new Error(`peer-origin must exactly match ${expectedPeerOrigin}`);
  }

  const peerAudience = String(requireFlag(raw, 'peer-audience', 'peer-audience')).trim();
  const relayAudience = String(requireFlag(raw, 'relay-audience', 'relay-audience')).trim();
  const tablePrefix = String(requireFlag(raw, 'table-prefix', 'table-prefix')).trim();
  if (!TABLE_PREFIX_RE.test(tablePrefix)) {
    throw new Error(
      `Invalid table-prefix: ${tablePrefix} (3-41 alphanumeric characters starting with a letter)`,
    );
  }

  return {
    help: false,
    tenantId,
    subscriptionId,
    region,
    resourceGroup,
    webAppName,
    servicePlanResourceId,
    storageResourceGroup,
    storageAccount,
    packageContainer,
    workspaceName,
    appInsightsName,
    peerPrincipalId,
    relayPrincipalOids,
    relayOrigins,
    relayBindingsB64,
    relayBindingsConfigured: Boolean(relayBindingsJson),
    legacyRelayOids,
    peerOrigin,
    peerAudience,
    relayAudience,
    tablePrefix,
    skipBuild: Boolean(raw['skip-build']),
    planOnly: Boolean(raw['plan-only']),
  };
}

export async function runPeerDeploy(argv, deps = {}) {
  const log = deps.log ?? console.log;
  const sleep = deps.sleep ?? defaultSleep;
  const fetchImpl = deps.fetch ?? globalThis.fetch;
  const rootDir = deps.rootDir ?? PEER_ROOT;
  const npmRunner = deps.runNpm ?? runNpm;
  const gitRunner = deps.runGit ?? runGit;
  const zipBuilder = deps.createZipArchive ?? createZipArchive;

  const opts = parsePeerDeployArgs(argv);
  if (opts.help) {
    log(USAGE);
    return { help: true };
  }

  log(
    `Peer exact deployment: ${opts.resourceGroup}/${opts.webAppName}; principal=${opts.peerPrincipalId}; Plan=${opts.servicePlanResourceId}`,
  );
  log(
    `Run From Package: ${opts.storageResourceGroup}/${opts.storageAccount}/${opts.packageContainer}; workspace=${opts.workspaceName}; insights=${opts.appInsightsName}`,
  );
  log(
    `AAD: tenant=${opts.tenantId}; peer audience=${opts.peerAudience}; relay audience=${opts.relayAudience}; relay OIDs=${opts.relayPrincipalOids.join(',')}; origins=${opts.relayOrigins.join(',')}`,
  );
  log(
    `Relay/origin binding configured=${opts.relayBindingsConfigured}; legacy owner OIDs=${opts.legacyRelayOids.join(',')}`,
  );
  log('Token-only AAD upload/mount (standard Entra JWT / jose JWKS); no secrets, account keys or SAS.');
  log('PEER_SEND_OWNER_OID defaults to false; later explicit true/false app settings are preserved.');

  if (opts.planOnly) {
    return { planOnly: true, config: opts };
  }

  const az = deps.az ?? createAzRunner();
  const healthPollDelayMs = deps.healthPollDelayMs ?? 5_000;
  const healthMaxAttempts = deps.healthMaxAttempts ?? 60;

  verifySubscriptionTenant(az, opts.subscriptionId, opts.tenantId);

  const site = az(['webapp', 'show', '-g', opts.resourceGroup, '-n', opts.webAppName, '-o', 'json'], {
    json: true,
  });
  const expectedSiteId = `/subscriptions/${opts.subscriptionId}/resourceGroups/${opts.resourceGroup}/providers/Microsoft.Web/sites/${opts.webAppName}`;
  const sitePlanId = String(site?.serverFarmId || site?.appServicePlanId || '');
  if (
    String(site?.id ?? '').toLowerCase() !== expectedSiteId.toLowerCase() ||
    sitePlanId.toLowerCase() !== opts.servicePlanResourceId.toLowerCase() ||
    String(site?.identity?.principalId ?? '').toLowerCase() !== opts.peerPrincipalId.toLowerCase()
  ) {
    throw new Error('Peer app resource, Plan or principal mismatch');
  }
  if (normalizeLocation(site?.location) !== normalizeLocation(opts.region)) {
    throw new Error('Peer app region mismatch');
  }

  const existingSettings =
    az(
      [
        'webapp',
        'config',
        'appsettings',
        'list',
        '-g',
        opts.resourceGroup,
        '-n',
        opts.webAppName,
        '-o',
        'json',
      ],
      { json: true },
    ) ?? [];
  const sendOwnerOid = resolveSendOwnerOidSetting(existingSettings);
  log(`Resolved PEER_SEND_OWNER_OID=${sendOwnerOid}`);

  const storage = az(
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
  const expectedStorageId = `/subscriptions/${opts.subscriptionId}/resourceGroups/${opts.storageResourceGroup}/providers/Microsoft.Storage/storageAccounts/${opts.storageAccount}`;
  if (
    String(storage?.id ?? '').toLowerCase() !== expectedStorageId.toLowerCase() ||
    storage.allowSharedKeyAccess !== false ||
    storage.defaultToOAuthAuthentication !== true ||
    storage.allowBlobPublicAccess !== false ||
    storage.minimumTlsVersion !== 'TLS1_2'
  ) {
    throw new Error('Exact storage mismatch or unsafe storage configuration');
  }
  if (normalizeLocation(storage.location) !== normalizeLocation(opts.region)) {
    throw new Error('Package storage region mismatch');
  }

  const workspaceId = az([
    'monitor',
    'log-analytics',
    'workspace',
    'show',
    '-g',
    opts.resourceGroup,
    '-n',
    opts.workspaceName,
    '--query',
    'id',
    '-o',
    'tsv',
  ]);
  const expectedWorkspaceId = `/subscriptions/${opts.subscriptionId}/resourceGroups/${opts.resourceGroup}/providers/Microsoft.OperationalInsights/workspaces/${opts.workspaceName}`;
  if (workspaceId.toLowerCase() !== expectedWorkspaceId.toLowerCase()) {
    throw new Error('Log Analytics workspace mismatch');
  }

  const insights = az(
    [
      'monitor',
      'app-insights',
      'component',
      'show',
      '-g',
      opts.resourceGroup,
      '--app',
      opts.appInsightsName,
      '-o',
      'json',
    ],
    { json: true },
  );
  const expectedInsightsId = `/subscriptions/${opts.subscriptionId}/resourceGroups/${opts.resourceGroup}/providers/Microsoft.Insights/components/${opts.appInsightsName}`;
  if (
    String(insights?.id ?? '').toLowerCase() !== expectedInsightsId.toLowerCase() ||
    String(insights?.workspaceResourceId ?? '').toLowerCase() !== workspaceId.toLowerCase() ||
    !insights?.connectionString
  ) {
    throw new Error('Application Insights resource or workspace mismatch');
  }

  const buildSha = resolvePeerBuildSha(rootDir, gitRunner);
  if (!opts.skipBuild) {
    npmRunner(['run', 'build'], { cwd: rootDir });
  }

  const deploymentId = (deps.randomUUID ?? randomUUID)().replaceAll('-', '');
  const stageDir = join(rootDir, '.deploy', deploymentId);
  mkdirSync(stageDir, { recursive: true });
  cpSync(join(rootDir, 'dist'), join(stageDir, 'dist'), { recursive: true });
  copyFileSync(join(rootDir, 'package.json'), join(stageDir, 'package.json'));
  copyFileSync(join(rootDir, 'package-lock.json'), join(stageDir, 'package-lock.json'));
  npmRunner(['ci', '--omit=dev', '--ignore-scripts', '--prefix', stageDir], { cwd: rootDir });
  writeFileSync(
    join(stageDir, 'deploy-marker.json'),
    JSON.stringify({ deploymentId, builtAt: new Date().toISOString(), buildSha }, null, 2),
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
  const containerScope = `${expectedStorageId}/blobServices/default/containers/${opts.packageContainer}`;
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
      String(entry?.principalId ?? '').toLowerCase() === opts.peerPrincipalId.toLowerCase(),
  );
  if (!hasReader) {
    az([
      'role',
      'assignment',
      'create',
      '--assignee-object-id',
      opts.peerPrincipalId,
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
    'node dist/index.js',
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
    { name: 'NODE_ENV', value: 'production' },
    { name: 'SCM_DO_BUILD_DURING_DEPLOYMENT', value: 'false' },
    { name: 'ENABLE_ORYX_BUILD', value: 'false' },
    { name: 'PEER_PUBLIC_URL', value: opts.peerOrigin },
    { name: 'PEER_AAD_TENANT_ID', value: opts.tenantId },
    { name: 'PEER_AAD_AUDIENCE', value: opts.peerAudience },
    { name: 'PEER_DEPLOYMENT_ID', value: deploymentId },
    { name: 'PEER_BUILD_SHA', value: buildSha },
    { name: 'PEER_SEND_OWNER_OID', value: sendOwnerOid },
    { name: 'PEER_ALLOWED_RELAY_OIDS', value: opts.relayPrincipalOids.join(',') },
    { name: 'PEER_ALLOWED_RELAY_ORIGINS', value: opts.relayOrigins.join(',') },
    { name: 'PEER_RELAY_BINDINGS_B64', value: opts.relayBindingsB64 },
    { name: 'PEER_LEGACY_RELAY_OIDS', value: opts.legacyRelayOids.join(',') },
    { name: 'PEER_TABLES_ENDPOINT', value: storage.primaryEndpoints.table },
    { name: 'PEER_TABLE_PREFIX', value: opts.tablePrefix },
    { name: 'PEER_RELAY_AUDIENCE', value: opts.relayAudience },
    { name: 'APPLICATIONINSIGHTS_CONNECTION_STRING', value: insights.connectionString },
    { name: 'ApplicationInsightsAgent_EXTENSION_VERSION', value: '~3' },
  ];
  await withTempJsonFile('twin-peer-deploy-settings', appSettings, (settingsFile) => {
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

  // App settings update (new WEBSITE_RUN_FROM_PACKAGE + PEER_DEPLOYMENT_ID) already triggers a single clean recycle.
  const healthUrl = `${opts.peerOrigin}/healthz`;
  for (let i = 0; i < healthMaxAttempts; i++) {
    try {
      const res = await fetchImpl(healthUrl, { signal: AbortSignal.timeout(10_000) });
      if (res.ok) {
        const health = await res.json();
        const workersReady =
          !health.workers ||
          (Boolean(health.workers.retry?.ready) && Boolean(health.workers.task?.ready));
        if (health.status === 'ok' && health.deploymentId === deploymentId && workersReady) {
          rmSync(stageDir, { recursive: true, force: true });
          rmSync(zipPath, { force: true });
          log(JSON.stringify(health, null, 2));
          return health;
        }
        if (health.deploymentId === deploymentId && !workersReady) {
          log(
            `Waiting for peer workers: retry=${Boolean(health.workers?.retry?.ready)} task=${Boolean(health.workers?.task?.ready)}`,
          );
        }
      }
    } catch (err) {
      log(`Waiting for peer startup: ${err instanceof Error ? err.message : String(err)}`);
    }
    if (i + 1 < healthMaxAttempts) await sleep(healthPollDelayMs);
  }

  throw new Error(`Peer deployment did not become healthy; package retained at ${zipPath}`);
}

if (isMainModule(import.meta.url)) {
  runPeerDeploy(process.argv.slice(2)).catch((err) => {
    console.error(err instanceof Error ? err.message : String(err));
    process.exit(1);
  });
}
