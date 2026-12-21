#!/usr/bin/env node
// Copyright (c) Microsoft Corporation.
// Licensed under the MIT License.

// twin-peer-service/scripts/provision.mjs
//
// Cross-platform (Windows/macOS/Linux) create-only provisioning for
// twin-peer-service using standard Entra RS256 JWT / jose JWKS authentication
// (zero client secrets, zero storage keys).

import {
  assertContainerName,
  assertGuid,
  assertHttpsOrigin,
  assertResourceName,
  assertServicePlanId,
  assertStorageAccount,
  assertWebAppName,
  createAzRunner,
  isMainModule,
  normalizeLocation,
  parseCli,
  requireFlag,
  splitCsvValues,
  verifySubscriptionTenant,
  withTempJsonFile,
} from '../../scripts/azure-deploy-common.mjs';

const TABLE_PREFIX_RE = /^[A-Za-z][A-Za-z0-9]{2,40}$/;

export const USAGE = `Usage: node twin-peer-service/scripts/provision.mjs [options]

Required options:
  --tenant-id <guid>                 Target Microsoft Entra tenant ID
  --subscription-id <guid>           Target Azure subscription ID in --tenant-id
  --region <region>                  Azure region matching the App Service Plan
  --resource-group <name>            Existing Resource Group for the Peer Web App & monitoring
  --web-app-name <name>              New globally unique Peer Web App name
  --service-plan-resource-id <id>    Exact ARM resource ID of existing Linux App Service Plan
  --storage-resource-group <name>    Existing Resource Group for new OAuth-only Storage Account
  --storage-account <name>           New OAuth-only Storage Account name (3-24 lowercase alnum)
  --package-container <name>         Blob container name for Run-From-Package zips
  --workspace-name <name>            New Log Analytics workspace name
  --app-insights-name <name>         New Application Insights component name
  --relay-principal-oids <csv>       Allowed Relay managed identity OID(s) (repeatable or CSV)
  --relay-origins <csv>              Allowed Relay HTTPS origin(s) (repeatable or CSV)
  --relay-bindings-json <json>       JSON mapping each Relay OID to its allowed HTTPS origin(s)
  --peer-origin <https-origin>       Must match https://<web-app-name>.azurewebsites.net
  --peer-audience <uri-or-guid>      Entra audience accepted by this Peer Service
  --relay-audience <uri-or-guid>     Entra audience requested when calling Relays
  --table-prefix <prefix>            Azure Table prefix (3-41 alnum starting with letter)

Optional options:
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
  'relay-principal-oids': { type: 'string', multiple: true },
  'relay-origins': { type: 'string', multiple: true },
  'relay-bindings-json': { type: 'string' },
  'peer-origin': { type: 'string' },
  'peer-audience': { type: 'string' },
  'relay-audience': { type: 'string' },
  'table-prefix': { type: 'string' },
  'plan-only': { type: 'boolean', default: false },
};

export function validateRelayBindings(rawJson, relayPrincipalOids, relayOrigins) {
  let parsed;
  try {
    parsed = JSON.parse(rawJson);
  } catch (err) {
    throw new Error(
      `relay-bindings-json must be valid JSON: ${err instanceof Error ? err.message : String(err)}`,
    );
  }
  if (!parsed || typeof parsed !== 'object' || Array.isArray(parsed)) {
    throw new Error('relay-bindings-json must be a JSON object');
  }
  const normalized = {};
  for (const [key, val] of Object.entries(parsed)) {
    normalized[key.toLowerCase()] = val;
  }
  if (Object.keys(normalized).length !== relayPrincipalOids.length) {
    throw new Error('relay-bindings-json must bind every and only allowed Relay object ID');
  }
  const seenOrigins = new Set();
  const resolved = {};
  for (const oid of relayPrincipalOids) {
    const rawBound = normalized[oid];
    if (!Array.isArray(rawBound) || rawBound.length === 0) {
      throw new Error(`relay-bindings-json is missing Relay OID ${oid}`);
    }
    const boundOrigins = [
      ...new Set(rawBound.map((origin) => assertHttpsOrigin(origin, 'relay-bindings-json'))),
    ];
    for (const origin of boundOrigins) {
      if (!relayOrigins.includes(origin)) {
        throw new Error(`relay-bindings-json contains an unapproved origin for ${oid}: ${origin}`);
      }
      if (seenOrigins.has(origin)) {
        throw new Error(
          `relay-bindings-json must bind each origin to exactly one relay principal: ${origin}`,
        );
      }
      seenOrigins.add(origin);
    }
    resolved[oid] = boundOrigins;
  }
  return {
    bindings: resolved,
    bindingsB64: Buffer.from(JSON.stringify(resolved), 'utf8').toString('base64'),
  };
}

export function parsePeerProvisionArgs(argv) {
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

  const relayBindingsJson = requireFlag(raw, 'relay-bindings-json', 'relay-bindings-json');
  const { bindingsB64: relayBindingsB64 } = validateRelayBindings(
    relayBindingsJson,
    relayPrincipalOids,
    relayOrigins,
  );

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
    relayPrincipalOids,
    relayOrigins,
    relayBindingsB64,
    peerOrigin,
    peerAudience,
    relayAudience,
    tablePrefix,
    planOnly: Boolean(raw['plan-only']),
  };
}

function ensureRole(az, principalId, principalType, role, scope) {
  const assignments =
    az(
      [
        'role',
        'assignment',
        'list',
        '--scope',
        scope,
        '--include-inherited',
        '--role',
        role,
        '-o',
        'json',
      ],
      { json: true },
    ) ?? [];
  const hasRole = assignments.some(
    (entry) => String(entry?.principalId ?? '').toLowerCase() === principalId.toLowerCase(),
  );
  if (!hasRole) {
    az([
      'role',
      'assignment',
      'create',
      '--assignee-object-id',
      principalId,
      '--assignee-principal-type',
      principalType,
      '--role',
      role,
      '--scope',
      scope,
      '-o',
      'none',
    ]);
  }
}

export async function runPeerProvision(argv, deps = {}) {
  const log = deps.log ?? console.log;
  const opts = parsePeerProvisionArgs(argv);
  if (opts.help) {
    log(USAGE);
    return { help: true };
  }

  log(
    `Peer create-only target: ${opts.resourceGroup}/${opts.webAppName} (${opts.region}), Plan=${opts.servicePlanResourceId}`,
  );
  log(
    `New storage/monitoring: ${opts.storageResourceGroup}/${opts.storageAccount}/${opts.packageContainer}; workspace=${opts.resourceGroup}/${opts.workspaceName}; insights=${opts.resourceGroup}/${opts.appInsightsName}`,
  );
  log(
    `AAD: tenant=${opts.tenantId}; peer audience=${opts.peerAudience}; relay audience=${opts.relayAudience}; relay OIDs=${opts.relayPrincipalOids.join(',')}; origins=${opts.relayOrigins.join(',')}`,
  );
  log(
    'Token-only: system managed identity, standard Entra JWT (jose JWKS), AAD storage data plane, no secrets, account keys or SAS.',
  );

  if (opts.planOnly) {
    return { planOnly: true, config: opts };
  }

  const az = deps.az ?? createAzRunner();
  verifySubscriptionTenant(az, opts.subscriptionId, opts.tenantId);

  const group = az(['group', 'show', '-n', opts.resourceGroup, '-o', 'json'], { json: true });
  if (!group?.id) throw new Error(`ResourceGroup ${opts.resourceGroup} was not found`);
  const storageGroup = az(['group', 'show', '-n', opts.storageResourceGroup, '-o', 'json'], {
    json: true,
  });
  if (!storageGroup?.id) {
    throw new Error(`StorageResourceGroup ${opts.storageResourceGroup} was not found`);
  }

  const plan = az(['appservice', 'plan', 'show', '--ids', opts.servicePlanResourceId, '-o', 'json'], {
    json: true,
  });
  const linuxPlan =
    plan?.reserved === true ||
    String(plan?.kind ?? '')
      .split(',')
      .map((s) => s.trim().toLowerCase())
      .includes('linux');
  if (
    String(plan?.id ?? '').toLowerCase() !== opts.servicePlanResourceId.toLowerCase() ||
    !linuxPlan ||
    normalizeLocation(plan?.location) !== normalizeLocation(opts.region)
  ) {
    throw new Error('service-plan-resource-id must resolve to the exact Linux Plan in region');
  }

  const existingResources =
    az(['resource', 'list', '--subscription', opts.subscriptionId, '-o', 'json'], { json: true }) ??
    [];
  const mustNotExist = [
    { type: 'Microsoft.Web/sites', name: opts.webAppName },
    { type: 'Microsoft.Storage/storageAccounts', name: opts.storageAccount },
    { type: 'Microsoft.OperationalInsights/workspaces', name: opts.workspaceName },
    { type: 'Microsoft.Insights/components', name: opts.appInsightsName },
  ];
  for (const entry of mustNotExist) {
    const collision = existingResources.find(
      (r) =>
        String(r?.type ?? '').toLowerCase() === entry.type.toLowerCase() &&
        String(r?.name ?? '').toLowerCase() === entry.name.toLowerCase(),
    );
    if (collision) {
      throw new Error(`Create-only provisioning refuses existing ${entry.type}/${entry.name}`);
    }
  }

  az([
    'storage',
    'account',
    'create',
    '-g',
    opts.storageResourceGroup,
    '-n',
    opts.storageAccount,
    '-l',
    opts.region,
    '--sku',
    'Standard_LRS',
    '--kind',
    'StorageV2',
    '--allow-shared-key-access',
    'false',
    '--allow-blob-public-access',
    'false',
    '--min-tls-version',
    'TLS1_2',
    '--default-action',
    'Allow',
    '-o',
    'none',
  ]);
  const storageResourceId = `/subscriptions/${opts.subscriptionId}/resourceGroups/${opts.storageResourceGroup}/providers/Microsoft.Storage/storageAccounts/${opts.storageAccount}`;
  az([
    'resource',
    'update',
    '--ids',
    storageResourceId,
    '--set',
    'properties.allowSharedKeyAccess=false',
    'properties.defaultToOAuthAuthentication=true',
    'properties.minimumTlsVersion=TLS1_2',
    'properties.allowBlobPublicAccess=false',
    '-o',
    'none',
  ]);
  const storage = az(
    ['storage', 'account', 'show', '-g', opts.storageResourceGroup, '-n', opts.storageAccount, '-o', 'json'],
    { json: true },
  );
  if (
    storage?.allowSharedKeyAccess !== false ||
    storage?.defaultToOAuthAuthentication !== true ||
    storage?.allowBlobPublicAccess !== false ||
    storage?.minimumTlsVersion !== 'TLS1_2'
  ) {
    throw new Error('New storage security settings could not be verified');
  }

  az([
    'monitor',
    'log-analytics',
    'workspace',
    'create',
    '-g',
    opts.resourceGroup,
    '-n',
    opts.workspaceName,
    '-l',
    opts.region,
    '-o',
    'none',
  ]);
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
  if (!workspaceId) throw new Error('New Log Analytics workspace was not found');

  az([
    'monitor',
    'app-insights',
    'component',
    'create',
    '--app',
    opts.appInsightsName,
    '-g',
    opts.resourceGroup,
    '-l',
    opts.region,
    '--workspace',
    workspaceId,
    '--kind',
    'web',
    '--application-type',
    'web',
    '-o',
    'none',
  ]);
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
    throw new Error('New Application Insights resource or workspace could not be verified');
  }

  az([
    'webapp',
    'create',
    '-g',
    opts.resourceGroup,
    '-p',
    opts.servicePlanResourceId,
    '-n',
    opts.webAppName,
    '--runtime',
    'NODE:24-lts',
    '--assign-identity',
    '[system]',
    '--https-only',
    'true',
    '-o',
    'none',
  ]);
  const site = az(['webapp', 'show', '-g', opts.resourceGroup, '-n', opts.webAppName, '-o', 'json'], {
    json: true,
  });
  const expectedSiteId = `/subscriptions/${opts.subscriptionId}/resourceGroups/${opts.resourceGroup}/providers/Microsoft.Web/sites/${opts.webAppName}`;
  const sitePlanId = String(site?.serverFarmId || site?.appServicePlanId || '');
  if (
    String(site?.id ?? '').toLowerCase() !== expectedSiteId.toLowerCase() ||
    sitePlanId.toLowerCase() !== opts.servicePlanResourceId.toLowerCase() ||
    !site?.identity?.principalId
  ) {
    throw new Error('New peer app has an unexpected resource ID, Plan or identity');
  }

  const storageScope = storage.id;
  ensureRole(az, site.identity.principalId, 'ServicePrincipal', 'Storage Table Data Contributor', storageScope);
  const operatorOid = az(['ad', 'signed-in-user', 'show', '--query', 'id', '-o', 'tsv']);
  if (!operatorOid) {
    throw new Error('An az-logged-in user is required for token-only package upload');
  }
  ensureRole(az, operatorOid, 'User', 'Storage Blob Data Contributor', storageScope);

  az([
    'webapp',
    'config',
    'set',
    '-g',
    opts.resourceGroup,
    '-n',
    opts.webAppName,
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
    { name: 'NODE_ENV', value: 'production' },
    { name: 'SCM_DO_BUILD_DURING_DEPLOYMENT', value: 'false' },
    { name: 'ENABLE_ORYX_BUILD', value: 'false' },
    { name: 'PEER_PUBLIC_URL', value: opts.peerOrigin },
    { name: 'PEER_AAD_TENANT_ID', value: opts.tenantId },
    { name: 'PEER_AAD_AUDIENCE', value: opts.peerAudience },
    { name: 'PEER_ALLOWED_RELAY_OIDS', value: opts.relayPrincipalOids.join(',') },
    { name: 'PEER_ALLOWED_RELAY_ORIGINS', value: opts.relayOrigins.join(',') },
    { name: 'PEER_RELAY_BINDINGS_B64', value: opts.relayBindingsB64 },
    { name: 'PEER_TABLES_ENDPOINT', value: storage.primaryEndpoints.table },
    { name: 'PEER_TABLE_PREFIX', value: opts.tablePrefix },
    { name: 'PEER_RELAY_AUDIENCE', value: opts.relayAudience },
    { name: 'APPLICATIONINSIGHTS_CONNECTION_STRING', value: insights.connectionString },
    { name: 'ApplicationInsightsAgent_EXTENSION_VERSION', value: '~3' },
  ];
  await withTempJsonFile('twin-peer-provision-settings', appSettings, (settingsFile) => {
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

  const summary = {
    resourceId: site.id,
    principalId: site.identity.principalId,
    origin: opts.peerOrigin,
    plan: opts.servicePlanResourceId,
    storageId: storage.id,
    workspaceId,
    appInsights: expectedInsightsId,
    packageContainer: opts.packageContainer,
  };
  log(JSON.stringify(summary, null, 2));
  return summary;
}

if (isMainModule(import.meta.url)) {
  runPeerProvision(process.argv.slice(2)).catch((err) => {
    console.error(err instanceof Error ? err.message : String(err));
    process.exit(1);
  });
}
