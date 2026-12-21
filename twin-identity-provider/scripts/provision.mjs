#!/usr/bin/env node
// Copyright (c) Microsoft Corporation.
// Licensed under the MIT License.

// twin-identity-provider/scripts/provision.mjs
//
// Cross-platform (Windows/macOS/Linux) fully parameterized, create-only
// provisioning for twin-identity-provider. Zero hardcoded defaults,
// zero secrets/keys.

import {
  assertContainerName,
  assertGuid,
  assertResourceName,
  assertServicePlanId,
  assertStorageAccount,
  assertWebAppName,
  createAzRunner,
  isMainModule,
  normalizeLocation,
  parseCli,
  requireFlag,
  verifySubscriptionTenant,
} from '../../scripts/azure-deploy-common.mjs';

const INSTANCE_ID_RE = /^(0|[1-9][0-9]*)$/;
const PROVIDER_ID_RE = /^[A-Za-z0-9][A-Za-z0-9._-]{1,63}$/;

export const USAGE = `Usage: node twin-identity-provider/scripts/provision.mjs [options]

All target options are required (zero hardcoded defaults):
  --tenant-id <guid>                 Target Microsoft Entra tenant ID
  --subscription-id <guid>           Target Azure subscription ID in --tenant-id
  --environment <test|prod>          Owning relay TWIN_ENVIRONMENT label
  --instance-id <n>                  Owning relay TWIN_INSTANCE_ID (canonical non-negative integer)
  --resource-group <name>            Existing Resource Group for the provider Web App
  --web-app-name <name>              New globally unique provider Web App name
  --service-plan-resource-id <id>    Exact ARM resource ID of existing Linux App Service Plan
  --relay-resource-group <name>      Resource Group of the owning Twin Relay Web App
  --relay-web-app-name <name>        Owning Twin Relay Web App name
  --storage-resource-group <name>    Resource Group of the OAuth-only package Storage Account
  --storage-account <name>           Existing OAuth-only Storage Account name
  --package-container <name>         Blob container name for provider Run-From-Package zips
  --provider-id <id>                 Provider identifier (e.g. idp-01)

Optional options:
  --plan-only                        Print exact plan and exit without calling az
  -h, --help                         Show this help`;

const CLI_OPTIONS = {
  'tenant-id': { type: 'string' },
  'subscription-id': { type: 'string' },
  environment: { type: 'string' },
  'instance-id': { type: 'string' },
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

export function parseIdpCommonArgs(raw) {
  const tenantId = assertGuid(requireFlag(raw, 'tenant-id', 'tenant-id'), 'tenant-id');
  const subscriptionId = assertGuid(
    requireFlag(raw, 'subscription-id', 'subscription-id'),
    'subscription-id',
  );
  const environment = String(requireFlag(raw, 'environment', 'environment')).trim().toLowerCase();
  if (environment !== 'test' && environment !== 'prod') {
    throw new Error(`Invalid environment: ${raw.environment} (expected test or prod)`);
  }
  const instanceId = String(requireFlag(raw, 'instance-id', 'instance-id')).trim();
  if (!INSTANCE_ID_RE.test(instanceId)) {
    throw new Error(
      `Invalid instance-id: ${instanceId} (expected canonical non-negative integer)`,
    );
  }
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
  const relayResourceGroup = assertResourceName(
    requireFlag(raw, 'relay-resource-group', 'relay-resource-group'),
    'relay-resource-group',
    2,
  );
  const relayWebAppName = assertWebAppName(
    requireFlag(raw, 'relay-web-app-name', 'relay-web-app-name'),
    'relay-web-app-name',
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
  const providerId = String(requireFlag(raw, 'provider-id', 'provider-id')).trim();
  if (!PROVIDER_ID_RE.test(providerId)) {
    throw new Error(`Invalid provider-id: ${providerId}`);
  }

  return {
    tenantId,
    subscriptionId,
    environment,
    instanceId,
    resourceGroup,
    webAppName,
    servicePlanResourceId,
    relayResourceGroup,
    relayWebAppName,
    storageResourceGroup,
    storageAccount,
    packageContainer,
    providerId,
    planOnly: Boolean(raw['plan-only']),
  };
}

export function parseIdpProvisionArgs(argv) {
  const raw = parseCli(argv, CLI_OPTIONS, USAGE);
  if (raw.help) return { help: true };
  return { help: false, ...parseIdpCommonArgs(raw) };
}

function getSetting(settings, name) {
  return settings.find((entry) => entry?.name === name)?.value;
}

export async function runIdpProvision(argv, deps = {}) {
  const log = deps.log ?? console.log;
  const opts = parseIdpProvisionArgs(argv);
  if (opts.help) {
    log(USAGE);
    return { help: true };
  }

  log(
    `Provider-only provisioning: ${opts.resourceGroup}/${opts.webAppName}; existing Plan ${opts.servicePlanResourceId}; owning relay ${opts.relayResourceGroup}/${opts.relayWebAppName}`,
  );
  log(
    `Provider ID/storage: ${opts.providerId}; ${opts.storageResourceGroup}/${opts.storageAccount}/${opts.packageContainer} (tenant=${opts.tenantId})`,
  );
  log(
    'Creates only the provider App Service. No Plan, storage, container, bot, UAMI or relay configuration is created or changed.',
  );

  if (opts.planOnly) {
    return { planOnly: true, config: opts };
  }

  const az = deps.az ?? createAzRunner();
  verifySubscriptionTenant(az, opts.subscriptionId, opts.tenantId);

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
  const actualEnv = getSetting(relaySettings, 'TWIN_ENVIRONMENT');
  const actualInstance = getSetting(relaySettings, 'TWIN_INSTANCE_ID') || '0';
  if (actualEnv !== opts.environment || actualInstance !== opts.instanceId) {
    throw new Error('Owning relay environment/instance mismatch');
  }
  const relayTenant = getSetting(relaySettings, 'TWIN_AAD_TENANT_ID');
  if (relayTenant && relayTenant.toLowerCase() !== opts.tenantId.toLowerCase()) {
    throw new Error(
      `Owning relay TWIN_AAD_TENANT_ID=${relayTenant} does not match --tenant-id ${opts.tenantId}`,
    );
  }
  const managementClient = getSetting(relaySettings, 'TWIN_UAMI_CLIENT_ID');
  if (!managementClient) {
    throw new Error('Owning relay has no configured ARM management identity (TWIN_UAMI_CLIENT_ID)');
  }
  const managementOid = az(['ad', 'sp', 'show', '--id', managementClient, '--query', 'id', '-o', 'tsv']);
  if (!managementOid) {
    throw new Error('Could not resolve owning relay management identity OID');
  }

  const scope = `/subscriptions/${opts.subscriptionId}/resourceGroups/${opts.resourceGroup}`;
  const assignments =
    az(['role', 'assignment', 'list', '--scope', scope, '-o', 'json'], { json: true }) ?? [];
  const hasContributor = assignments.some(
    (entry) =>
      String(entry?.principalId ?? '').toLowerCase() === managementOid.toLowerCase() &&
      entry?.roleDefinitionName === 'Contributor' &&
      String(entry?.scope ?? '').toLowerCase() === scope.toLowerCase(),
  );
  if (!hasContributor) {
    throw new Error(
      'Exact target RG must already grant the relay management identity Contributor; refusing an extra existing-resource write',
    );
  }

  const hosting = az(
    ['appservice', 'plan', 'show', '--ids', opts.servicePlanResourceId, '-o', 'json'],
    { json: true },
  );
  const linuxPlan =
    hosting?.reserved === true ||
    String(hosting?.kind ?? '')
      .split(',')
      .map((s) => s.trim().toLowerCase())
      .includes('linux');
  if (
    String(hosting?.id ?? '').toLowerCase() !== opts.servicePlanResourceId.toLowerCase() ||
    !linuxPlan
  ) {
    throw new Error('service-plan-resource-id is not the exact existing Linux Plan');
  }
  const location = normalizeLocation(hosting.location);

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
  const expectedStorageSuffix = `/resourceGroups/${opts.storageResourceGroup}/providers/Microsoft.Storage/storageAccounts/${opts.storageAccount}`;
  if (
    !String(storage?.id ?? '')
      .toLowerCase()
      .endsWith(expectedStorageSuffix.toLowerCase()) ||
    storage.allowSharedKeyAccess !== false ||
    storage.defaultToOAuthAuthentication !== true ||
    storage.allowBlobPublicAccess !== false ||
    storage.minimumTlsVersion !== 'TLS1_2'
  ) {
    throw new Error('Exact package storage mismatch or unsafe storage configuration');
  }
  if (normalizeLocation(storage.location) !== location) {
    throw new Error('Package storage and Plan must be in the same region');
  }

  const groupExists = az(['group', 'exists', '-n', opts.resourceGroup, '-o', 'tsv']);
  if (groupExists !== 'true') {
    throw new Error(`Exact provider ResourceGroup ${opts.resourceGroup} must already exist`);
  }
  const group = az(['group', 'show', '-n', opts.resourceGroup, '-o', 'json'], { json: true });
  if (normalizeLocation(group?.location) !== location) {
    throw new Error('Provider ResourceGroup region mismatch');
  }

  const collisions =
    az(
      [
        'resource',
        'list',
        '--name',
        opts.webAppName,
        '--resource-type',
        'Microsoft.Web/sites',
        '-o',
        'json',
      ],
      { json: true },
    ) ?? [];
  if (collisions.length > 0) {
    throw new Error(`Create-only provisioning refuses existing App Service ${opts.webAppName}`);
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
    'NODE:22-lts',
    '--assign-identity',
    '[system]',
    '--https-only',
    'true',
    '-o',
    'none',
  ]);

  const expectedSiteId = `/subscriptions/${opts.subscriptionId}/resourceGroups/${opts.resourceGroup}/providers/Microsoft.Web/sites/${opts.webAppName}`;
  const site = az(
    ['resource', 'show', '--ids', expectedSiteId, '--api-version', '2023-12-01', '-o', 'json'],
    { json: true },
  );
  if (
    String(site?.id ?? '').toLowerCase() !== expectedSiteId.toLowerCase() ||
    String(site?.properties?.serverFarmId ?? '').toLowerCase() !==
      opts.servicePlanResourceId.toLowerCase() ||
    !site?.identity?.principalId
  ) {
    throw new Error('Created provider has unexpected Plan or identity');
  }

  const summary = {
    tenantId: opts.tenantId,
    environment: opts.environment,
    instanceId: opts.instanceId,
    providerId: opts.providerId,
    resourceGroup: opts.resourceGroup,
    app: opts.webAppName,
    resourceId: site.id,
    plan: hosting.id,
    storageAccount: opts.storageAccount,
    packageContainer: opts.packageContainer,
    location,
    providerPrincipalId: site.identity.principalId,
    managementPrincipalId: managementOid,
  };
  log(JSON.stringify(summary, null, 2));
  return summary;
}

if (isMainModule(import.meta.url)) {
  runIdpProvision(process.argv.slice(2)).catch((err) => {
    console.error(err instanceof Error ? err.message : String(err));
    process.exit(1);
  });
}
