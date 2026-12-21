#!/usr/bin/env node
// Copyright (c) Microsoft Corporation.
// Licensed under the MIT License.

// twin-relay/scripts/provision-external.mjs
//
// Cross-platform (Windows/macOS/Linux) secretless single-tenant provisioning
// for external / self-hosted Twin Relay deployments.
// Zero hardcoded internal defaults, zero client secrets, zero storage keys.

import { createHash, randomUUID } from 'node:crypto';
import { accessSync, constants, existsSync, writeFileSync } from 'node:fs';
import { dirname } from 'node:path';
import {
  assertGuid,
  assertHttpsUrlOrDisabled,
  assertResourceName,
  assertStorageAccount,
  assertTableName,
  assertWebAppName,
  createAzRunner,
  defaultSleep,
  isMainModule,
  parseCli,
  requireFlag,
  verifySubscriptionTenant,
  withRetry,
  withTempJsonFile,
} from '../../scripts/azure-deploy-common.mjs';

const AZURE_CLI_APP_ID = '04b07795-8ddb-461a-bbee-02f9e1bf7b46';
const PLAN_SKU_RE = /^[A-Za-z][A-Za-z0-9]*$/;
export const REQUIRED_RESOURCE_PROVIDERS = [
  'Microsoft.ManagedIdentity',
  'Microsoft.Web',
  'Microsoft.Storage',
  'Microsoft.BotService',
];

function ensureResourceProviders(az, log) {
  log(`==> Checking Azure resource providers (${REQUIRED_RESOURCE_PROVIDERS.join(', ')})`);
  for (const namespace of REQUIRED_RESOURCE_PROVIDERS) {
    const res = az(
      ['provider', 'show', '--namespace', namespace, '--query', 'registrationState', '-o', 'tsv'],
      { allowFailure: true },
    );
    const state = res.ok ? String(res.stdout ?? '').trim() : '';
    if (state.toLowerCase() === 'registered') continue;

    log(`==> Registering Azure resource provider ${namespace} (current state: ${state || 'unknown'})`);
    const reg = az(
      ['provider', 'register', '--namespace', namespace, '--wait', '-o', 'none'],
      { allowFailure: true },
    );
    if (!reg.ok) {
      const detail = (reg.stderr || reg.stdout || '').trim();
      throw new Error(
        `Failed to register Azure resource provider ${namespace} (state: ${state || 'unknown'}). ` +
          `Ask a subscription Owner/Contributor to run: az provider register --namespace ${namespace} --wait` +
          (detail ? `\n${detail}` : ''),
      );
    }
  }
}

export const USAGE = `Usage: node twin-relay/scripts/provision-external.mjs [options]

Required options:
  --tenant-id <guid>          Target Microsoft Entra tenant ID
  --subscription-id <guid>    Target Azure subscription ID in --tenant-id
  --region <region>           Azure region (e.g. eastus, westeurope)
  --resource-group <name>     Azure Resource Group name
  --web-app-name <name>       Globally unique App Service name (2-60 lowercase alnum/hyphens)
  --admins <csv>              Comma-separated admin emails, *@domain, or AAD OIDs

Optional options:
  --state-file <path>         Create a new deployment target JSON file after successful provisioning
  --service-plan <name>       App Service Plan name (default: <web-app-name>-plan)
  --plan-sku <sku>            Linux App Service Plan SKU (default: B1)
  --portal-uami-name <name>   Portal UAMI name (default: <web-app-name>-portal-id)
  --storage-account <name>    OAuth-only Storage Account name (default: deterministic twinext<hash8>)
  --table-name <name>         Primary registry table name (default: registry)
  --app-reg-app-id <guid>     Existing single-tenant Entra App ID to validate/reuse
  --portal-shortlink <url>    Optional HTTPS portal shortlink (or 'off')
  --community-url <url>       Optional HTTPS community URL (or 'off')
  --release-notes-url <url>   Optional HTTPS release notes URL (or 'off')
  --admin-contacts <text>     Optional admin contact display text
  --plan-only                 Print deterministic plan and exit without calling az
  -h, --help                  Show this help`;

const CLI_OPTIONS = {
  'state-file': { type: 'string' },
  'tenant-id': { type: 'string' },
  'subscription-id': { type: 'string' },
  region: { type: 'string' },
  'resource-group': { type: 'string' },
  'web-app-name': { type: 'string' },
  admins: { type: 'string' },
  'service-plan': { type: 'string' },
  'plan-sku': { type: 'string', default: 'B1' },
  'portal-uami-name': { type: 'string' },
  'storage-account': { type: 'string' },
  'table-name': { type: 'string', default: 'registry' },
  'app-reg-app-id': { type: 'string' },
  'portal-shortlink': { type: 'string', default: '' },
  'community-url': { type: 'string', default: '' },
  'release-notes-url': { type: 'string', default: '' },
  'admin-contacts': { type: 'string', default: '' },
  'plan-only': { type: 'boolean', default: false },
};

export function parseProvisionExternalArgs(argv) {
  const raw = parseCli(argv, CLI_OPTIONS, USAGE);
  if (raw.help) return { help: true };

  const tenantId = assertGuid(requireFlag(raw, 'tenant-id', 'tenant-id'), 'tenant-id');
  const subscriptionId = assertGuid(
    requireFlag(raw, 'subscription-id', 'subscription-id'),
    'subscription-id',
  );
  const region = assertResourceName(requireFlag(raw, 'region', 'region'), 'region');
  const resourceGroup = assertResourceName(
    requireFlag(raw, 'resource-group', 'resource-group'),
    'resource-group',
  );
  const webAppName = assertWebAppName(
    requireFlag(raw, 'web-app-name', 'web-app-name'),
    'web-app-name',
  );
  const admins = String(raw.admins ?? '').trim();
  if (!admins) {
    throw new Error(
      'admins must be a nonempty comma-separated list of emails, *@domain, or AAD OIDs',
    );
  }

  const appRegAppId = raw['app-reg-app-id']
    ? assertGuid(raw['app-reg-app-id'], 'app-reg-app-id')
    : '';
  const servicePlan = assertResourceName(
    raw['service-plan'] || `${webAppName}-plan`,
    'service-plan',
  );
  const portalUamiName = assertResourceName(
    raw['portal-uami-name'] || `${webAppName}-portal-id`,
    'portal-uami-name',
  );
  const planSku = String(raw['plan-sku'] || 'B1').trim();
  if (!PLAN_SKU_RE.test(planSku)) {
    throw new Error(`Invalid plan-sku: ${planSku}`);
  }

  let storageAccount = raw['storage-account'] ? String(raw['storage-account']) : '';
  if (!storageAccount.trim()) {
    const hash = createHash('sha256')
      .update(`${tenantId}/${subscriptionId}/${resourceGroup}/${webAppName}`, 'utf8')
      .digest('hex')
      .slice(0, 8);
    storageAccount = `twinext${hash}`;
  }
  storageAccount = assertStorageAccount(storageAccount, 'storage-account');

  const tableName = assertTableName(raw['table-name'] || 'registry', 'table-name');
  const tables = [...new Set([tableName, 'adminsettings', 'conversationrefs', 'presenceevents'])];
  for (const t of tables) assertTableName(t, 'table-name');

  const portalShortlink = assertHttpsUrlOrDisabled(raw['portal-shortlink'], 'portal-shortlink');
  const communityUrl = assertHttpsUrlOrDisabled(raw['community-url'], 'community-url');
  const releaseNotesUrl = assertHttpsUrlOrDisabled(raw['release-notes-url'], 'release-notes-url');
  const adminContacts = String(raw['admin-contacts'] ?? '').trim();

  const publicUrl = `https://${webAppName}.azurewebsites.net`;
  const redirectUri = `${publicUrl}/portal/auth/callback`;

  return {
    help: false,
    stateFile: raw['state-file'] === undefined ? undefined : requireFlag(raw, 'state-file', 'state-file'),
    tenantId,
    subscriptionId,
    region,
    resourceGroup,
    webAppName,
    admins,
    servicePlan,
    planSku,
    portalUamiName,
    storageAccount,
    tableName,
    tables,
    appRegAppId,
    portalShortlink,
    communityUrl,
    releaseNotesUrl,
    adminContacts,
    planOnly: Boolean(raw['plan-only']),
    publicUrl,
    redirectUri,
  };
}

export async function runProvisionExternal(argv, deps = {}) {
  const log = deps.log ?? console.log;
  const sleep = deps.sleep ?? defaultSleep;
  const opts = parseProvisionExternalArgs(argv);

  if (opts.help) {
    log(USAGE);
    return { help: true };
  }

  const authAppAction = opts.appRegAppId
    ? `reuse/validate ${opts.appRegAppId}`
    : `create single-tenant app reg (${opts.webAppName}-auth)`;

  log(
    `Target: tenant=${opts.tenantId}, subscription=${opts.subscriptionId}, rg=${opts.resourceGroup} (${opts.region})`,
  );
  log(`Web App: ${opts.webAppName} (${opts.publicUrl}), plan=${opts.servicePlan} (${opts.planSku} Linux)`);
  log(
    `Portal UAMI: ${opts.portalUamiName} (RG Contributor + Workload Identity Federation, zero client secrets)`,
  );
  log(
    `Auth App: ${authAppAction}, callback=${opts.redirectUri}, publicClient=WAM+localhost, scope=twin.connect, TWIN_WAM_OIDC_ENABLED=true`,
  );
  log(
    `Storage: ${opts.storageAccount} (allowSharedKeyAccess=false, defaultToOAuthAuthentication=true), tables=${opts.tables.join(',')}`,
  );
  log(`Resource providers: ${REQUIRED_RESOURCE_PROVIDERS.join(', ')} (verified/registered if needed)`);
  log(`Admins: ${opts.admins}`);
  log('Cookie signing: process-ephemeral CSPRNG (TWIN_COOKIE_SECRET is never generated or stored)');

  if (opts.planOnly) {
    return { planOnly: true, config: opts };
  }

  if (opts.stateFile) {
    if (existsSync(opts.stateFile)) throw new Error('--state-file already exists. Choose a new file.');
    accessSync(dirname(opts.stateFile), constants.W_OK);
  }

  const az = deps.az ?? createAzRunner();
  const retryDelayMs = deps.retryDelayMs ?? 10_000;
  const tableRetryDelayMs = deps.tableRetryDelayMs ?? 5_000;

  log(`==> Verifying active Azure CLI tenant for subscription ${opts.subscriptionId}`);
  verifySubscriptionTenant(az, opts.subscriptionId, opts.tenantId);

  ensureResourceProviders(az, log);

  log(`==> Resource group ${opts.resourceGroup}`);
  const groupExists = az(['group', 'exists', '-n', opts.resourceGroup, '-o', 'tsv']);
  if (groupExists !== 'true') {
    az(['group', 'create', '-n', opts.resourceGroup, '-l', opts.region, '-o', 'none']);
  }

  log(`==> Portal UAMI ${opts.portalUamiName}`);
  az([
    'identity',
    'create',
    '-g',
    opts.resourceGroup,
    '-n',
    opts.portalUamiName,
    '-l',
    opts.region,
    '-o',
    'none',
  ]);
  const portalUami = az(
    ['identity', 'show', '-g', opts.resourceGroup, '-n', opts.portalUamiName, '-o', 'json'],
    { json: true },
  );
  if (!portalUami?.id || !portalUami?.clientId || !portalUami?.principalId) {
    throw new Error(`Could not resolve Portal UAMI metadata for ${opts.portalUamiName}`);
  }

  log(`==> Granting ${opts.portalUamiName} Contributor on ${opts.resourceGroup}`);
  const rgScope = `/subscriptions/${opts.subscriptionId}/resourceGroups/${opts.resourceGroup}`;
  const existingRgRole = az(
    [
      'role',
      'assignment',
      'list',
      '--assignee',
      portalUami.principalId,
      '--scope',
      rgScope,
      '--role',
      'Contributor',
      '--query',
      '[].id',
      '-o',
      'tsv',
    ],
    { allowFailure: true },
  );
  if (!existingRgRole.ok || !existingRgRole.stdout) {
    await withRetry(
      'Portal UAMI Contributor role',
      () => {
        az([
          'role',
          'assignment',
          'create',
          '--assignee-object-id',
          portalUami.principalId,
          '--assignee-principal-type',
          'ServicePrincipal',
          '--role',
          'Contributor',
          '--scope',
          rgScope,
          '-o',
          'none',
        ]);
      },
      { attempts: 12, delayMs: retryDelayMs, sleep, log },
    );
  }

  log(`==> App Service Plan ${opts.servicePlan} (${opts.planSku} Linux)`);
  const existingPlan = az(
    ['appservice', 'plan', 'show', '-g', opts.resourceGroup, '-n', opts.servicePlan, '-o', 'json'],
    { allowFailure: true, json: true },
  );
  if (!existingPlan.ok || !existingPlan.value) {
    az([
      'appservice',
      'plan',
      'create',
      '-g',
      opts.resourceGroup,
      '-n',
      opts.servicePlan,
      '--is-linux',
      '--sku',
      opts.planSku,
      '-l',
      opts.region,
      '-o',
      'none',
    ]);
  }

  log(`==> Web App ${opts.webAppName}`);
  const existingApp = az(
    ['webapp', 'show', '-g', opts.resourceGroup, '-n', opts.webAppName, '-o', 'json'],
    { allowFailure: true, json: true },
  );
  if (!existingApp.ok || !existingApp.value) {
    az([
      'webapp',
      'create',
      '-g',
      opts.resourceGroup,
      '-p',
      opts.servicePlan,
      '-n',
      opts.webAppName,
      '--runtime',
      'NODE:22-lts',
      '--https-only',
      'true',
      '-o',
      'none',
    ]);
  }
  az([
    'webapp',
    'config',
    'set',
    '-g',
    opts.resourceGroup,
    '-n',
    opts.webAppName,
    '--min-tls-version',
    '1.2',
    '--ftps-state',
    'Disabled',
    '-o',
    'none',
  ]);

  log(`==> Assigning Portal UAMI and System-Assigned Identity to ${opts.webAppName}`);
  az([
    'webapp',
    'identity',
    'assign',
    '-g',
    opts.resourceGroup,
    '-n',
    opts.webAppName,
    '--identities',
    portalUami.id,
    '-o',
    'none',
  ]);
  az([
    'webapp',
    'identity',
    'assign',
    '-g',
    opts.resourceGroup,
    '-n',
    opts.webAppName,
    '-o',
    'none',
  ]);
  const systemPrincipalId = az([
    'webapp',
    'identity',
    'show',
    '-g',
    opts.resourceGroup,
    '-n',
    opts.webAppName,
    '--query',
    'principalId',
    '-o',
    'tsv',
  ]);
  if (!systemPrincipalId) {
    throw new Error(`Could not resolve System-Assigned Identity for ${opts.webAppName}`);
  }

  log(`==> Storage Account ${opts.storageAccount} (OAuth-only, shared keys disabled)`);
  const existingStorage = az(
    [
      'storage',
      'account',
      'show',
      '-g',
      opts.resourceGroup,
      '-n',
      opts.storageAccount,
      '-o',
      'json',
    ],
    { allowFailure: true, json: true },
  );
  if (!existingStorage.ok || !existingStorage.value) {
    az([
      'storage',
      'account',
      'create',
      '-g',
      opts.resourceGroup,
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
    az([
      'resource',
      'update',
      '--resource-type',
      'Microsoft.Storage/storageAccounts',
      '-g',
      opts.resourceGroup,
      '-n',
      opts.storageAccount,
      '--set',
      'properties.allowSharedKeyAccess=false',
      'properties.defaultToOAuthAuthentication=true',
      '-o',
      'none',
    ]);
  } else if (
    existingStorage.value.allowSharedKeyAccess !== false ||
    existingStorage.value.defaultToOAuthAuthentication !== true
  ) {
    throw new Error(
      `Existing storage account ${opts.storageAccount} must have allowSharedKeyAccess=false and defaultToOAuthAuthentication=true`,
    );
  }

  const storageScope = az([
    'storage',
    'account',
    'show',
    '-g',
    opts.resourceGroup,
    '-n',
    opts.storageAccount,
    '--query',
    'id',
    '-o',
    'tsv',
  ]);
  const storageEndpoint = az([
    'storage',
    'account',
    'show',
    '-g',
    opts.resourceGroup,
    '-n',
    opts.storageAccount,
    '--query',
    'primaryEndpoints.table',
    '-o',
    'tsv',
  ]);

  const operatorObjectId = az(['ad', 'signed-in-user', 'show', '--query', 'id', '-o', 'tsv']);
  for (const role of ['Storage Table Data Contributor', 'Storage Blob Data Contributor']) {
    const hasRole = az(
      [
        'role',
        'assignment',
        'list',
        '--assignee',
        operatorObjectId,
        '--scope',
        storageScope,
        '--include-inherited',
        '--role',
        role,
        '--query',
        'length(@)',
        '-o',
        'tsv',
      ],
      { allowFailure: true },
    );
    if (!hasRole.ok || Number.parseInt(hasRole.stdout || '0', 10) === 0) {
      az([
        'role',
        'assignment',
        'create',
        '--assignee-object-id',
        operatorObjectId,
        '--assignee-principal-type',
        'User',
        '--role',
        role,
        '--scope',
        storageScope,
        '-o',
        'none',
      ]);
    }
  }

  for (const table of opts.tables) {
    log(`==> Storage Table ${table} (AAD auth)`);
    await withRetry(
      `creating table ${table}`,
      () => {
        az([
          'storage',
          'table',
          'create',
          '--account-name',
          opts.storageAccount,
          '--name',
          table,
          '--auth-mode',
          'login',
          '-o',
          'none',
        ]);
      },
      { attempts: 12, delayMs: tableRetryDelayMs, sleep, log },
    );
  }

  log(
    '==> Granting Web App System-Assigned Identity Storage Table Data Contributor + Storage Blob Data Reader',
  );
  for (const role of ['Storage Table Data Contributor', 'Storage Blob Data Reader']) {
    const hasWebRole = az(
      [
        'role',
        'assignment',
        'list',
        '--assignee',
        systemPrincipalId,
        '--scope',
        storageScope,
        '--role',
        role,
        '--query',
        'length(@)',
        '-o',
        'tsv',
      ],
      { allowFailure: true },
    );
    if (!hasWebRole.ok || Number.parseInt(hasWebRole.stdout || '0', 10) === 0) {
      await withRetry(
        `Web App ${role}`,
        () => {
          az([
            'role',
            'assignment',
            'create',
            '--assignee-object-id',
            systemPrincipalId,
            '--assignee-principal-type',
            'ServicePrincipal',
            '--role',
            role,
            '--scope',
            storageScope,
            '-o',
            'none',
          ]);
        },
        { attempts: 12, delayMs: retryDelayMs, sleep, log },
      );
    }
  }

  log('==> Entra Single-Tenant App Registration (zero client secrets)');
  let appRegAppId = opts.appRegAppId;
  if (!appRegAppId) {
    const createdApp = az(
      [
        'ad',
        'app',
        'create',
        '--display-name',
        `${opts.webAppName}-auth`,
        '--sign-in-audience',
        'AzureADMyOrg',
        '--web-redirect-uris',
        opts.redirectUri,
        '-o',
        'json',
      ],
      { json: true },
    );
    appRegAppId = createdApp.appId;
    const scopeId = (deps.randomUUID ?? randomUUID)();

    const publicClientRedirectUris = [
      `ms-appx-web://Microsoft.AAD.BrokerPlugin/${appRegAppId}`,
      'http://localhost',
    ];
    const apiScopePayload = {
      identifierUris: [`api://${appRegAppId}`],
      publicClient: {
        redirectUris: publicClientRedirectUris,
      },
      api: {
        requestedAccessTokenVersion: 2,
        oauth2PermissionScopes: [
          {
            id: scopeId,
            adminConsentDescription:
              'Connect local Twin client to this organization Twin Relay',
            adminConsentDisplayName: 'Connect to Twin Relay',
            isEnabled: true,
            type: 'User',
            userConsentDescription:
              'Connect your local Twin client to this organization Twin Relay',
            userConsentDisplayName: 'Connect to Twin Relay',
            value: 'twin.connect',
          },
        ],
      },
    };
    const apiPreAuthPayload = {
      api: {
        preAuthorizedApplications: [
          {
            appId: AZURE_CLI_APP_ID,
            delegatedPermissionIds: [scopeId],
          },
        ],
      },
    };

    await withTempJsonFile('twin-ext-api-scope', apiScopePayload, async (apiScopeFile) => {
      await withRetry(
        'configuring identifierUri and twin.connect scope',
        () => {
          az([
            'rest',
            '--method',
            'PATCH',
            '--uri',
            `https://graph.microsoft.com/v1.0/applications/${createdApp.id}`,
            '--headers',
            'Content-Type=application/json',
            '--body',
            `@${apiScopeFile}`,
            '-o',
            'none',
          ]);
        },
        { attempts: 6, delayMs: tableRetryDelayMs, sleep, log },
      );
    });

    await withTempJsonFile('twin-ext-api-preauth', apiPreAuthPayload, async (apiPreAuthFile) => {
      await withRetry(
        'pre-authorizing Azure CLI for twin.connect',
        () => {
          az([
            'rest',
            '--method',
            'PATCH',
            '--uri',
            `https://graph.microsoft.com/v1.0/applications/${createdApp.id}`,
            '--headers',
            'Content-Type=application/json',
            '--body',
            `@${apiPreAuthFile}`,
            '-o',
            'none',
          ]);
        },
        { attempts: 6, delayMs: tableRetryDelayMs, sleep, log },
      );
    });

    const existingSp = az(['ad', 'sp', 'show', '--id', appRegAppId, '-o', 'json'], {
      allowFailure: true,
      json: true,
    });
    if (!existingSp.ok || !existingSp.value) {
      az(['ad', 'sp', 'create', '--id', appRegAppId, '-o', 'none']);
    }
  } else {
    const authApp = az(['ad', 'app', 'show', '--id', appRegAppId, '-o', 'json'], {
      json: true,
    });
    if (authApp.signInAudience && authApp.signInAudience !== 'AzureADMyOrg') {
      throw new Error(
        `Existing app-reg-app-id ${appRegAppId} has signInAudience=${authApp.signInAudience}; expected AzureADMyOrg (single-tenant)`,
      );
    }
    const scopes = authApp.api?.oauth2PermissionScopes ?? [];
    if (!scopes.some((s) => s.value === 'twin.connect' && s.isEnabled)) {
      throw new Error(
        `Existing app-reg-app-id ${appRegAppId} must expose an enabled 'twin.connect' delegated scope`,
      );
    }
    const existingCallbacks = (authApp.web?.redirectUris ?? []).filter(Boolean);
    if (!existingCallbacks.includes(opts.redirectUri)) {
      az([
        'ad',
        'app',
        'update',
        '--id',
        appRegAppId,
        '--web-redirect-uris',
        ...existingCallbacks,
        opts.redirectUri,
        '-o',
        'none',
      ]);
    }
    const wamRedirect = `ms-appx-web://Microsoft.AAD.BrokerPlugin/${appRegAppId}`;
    const requiredPublicRedirects = [wamRedirect, 'http://localhost'];
    const existingPublicRedirects = (authApp.publicClient?.redirectUris ?? []).filter(Boolean);
    const missingPublicRedirects = requiredPublicRedirects.filter(
      (uri) => !existingPublicRedirects.includes(uri),
    );
    if (missingPublicRedirects.length > 0) {
      try {
        az([
          'ad',
          'app',
          'update',
          '--id',
          appRegAppId,
          '--public-client-redirect-uris',
          ...existingPublicRedirects,
          ...missingPublicRedirects,
          '-o',
          'none',
        ]);
      } catch (err) {
        const errText = err instanceof Error ? err.message : String(err);
        if (/RedirectUriSchemeNotAllowed|InvalidRedirectUriScheme|specified scheme is not allowed by policy/i.test(errText) && missingPublicRedirects.includes('http://localhost')) {
          log(
            'WARN: Tenant policy rejected http://localhost publicClient redirect URI; keeping Windows WAM redirect only (macOS/Linux browser PKCE requires a tenant policy exception).',
          );
          if (!existingPublicRedirects.includes(wamRedirect)) {
            az([
              'ad',
              'app',
              'update',
              '--id',
              appRegAppId,
              '--public-client-redirect-uris',
              ...existingPublicRedirects,
              wamRedirect,
              '-o',
              'none',
            ]);
          }
        } else {
          throw err;
        }
      }
    }
  }

  log(`==> Configuring Workload Identity Federation credential on ${appRegAppId} for Portal UAMI`);
  const issuer = `https://login.microsoftonline.com/${opts.tenantId}/v2.0`;
  const existingFics =
    az(['ad', 'app', 'federated-credential', 'list', '--id', appRegAppId, '-o', 'json'], {
      json: true,
    }) ?? [];
  const hasFic = existingFics.some(
    (fic) =>
      fic.issuer === issuer &&
      fic.subject === portalUami.principalId &&
      Array.isArray(fic.audiences) &&
      fic.audiences.includes('api://AzureADTokenExchange'),
  );
  if (!hasFic) {
    const ficPayload = {
      name: `portal-uami-${opts.webAppName}`.slice(0, 60),
      issuer,
      subject: portalUami.principalId,
      description: `Workload identity federation for ${opts.webAppName} Portal UAMI`,
      audiences: ['api://AzureADTokenExchange'],
    };
    await withTempJsonFile('twin-ext-fic', ficPayload, (ficFile) => {
      az([
        'ad',
        'app',
        'federated-credential',
        'create',
        '--id',
        appRegAppId,
        '--parameters',
        `@${ficFile}`,
        '-o',
        'none',
      ]);
    });
  }

  log('==> Applying Web App Settings');
  const settings = [
    { name: 'TWIN_AAD_TENANT_ID', value: opts.tenantId },
    { name: 'TWIN_AAD_AUDIENCE', value: appRegAppId },
    { name: 'TWIN_UAMI_CLIENT_ID', value: portalUami.clientId },
    { name: 'TWIN_AAD_REQUIRED_SCOPE', value: 'twin.connect' },
    { name: 'TWIN_WAM_OIDC_ENABLED', value: 'true' },
    { name: 'TWIN_PUBLIC_BASE_URL', value: opts.publicUrl },
    { name: 'TWIN_ENVIRONMENT', value: 'prod' },
    { name: 'TWIN_AZURE_SUBSCRIPTION_ID', value: opts.subscriptionId },
    { name: 'TWIN_AZURE_RESOURCE_GROUP', value: opts.resourceGroup },
    { name: 'TWIN_AZURE_REGION', value: opts.region },
    { name: 'TWIN_ADMINS', value: opts.admins },
    { name: 'TWIN_REGISTRY_BACKEND', value: 'table' },
    { name: 'TWIN_TABLE_ENDPOINT', value: storageEndpoint },
    { name: 'TWIN_TABLE_NAME', value: opts.tableName },
    { name: 'TWIN_INSTANCE_ID', value: '0' },
    { name: 'RUNNING_ON_AZURE', value: '1' },
    { name: 'SCM_DO_BUILD_DURING_DEPLOYMENT', value: 'false' },
    { name: 'ENABLE_ORYX_BUILD', value: 'false' },
  ];
  if (opts.portalShortlink) {
    settings.push({ name: 'TWIN_PORTAL_SHORTLINK', value: opts.portalShortlink });
  }
  if (opts.communityUrl) {
    settings.push({ name: 'TWIN_COMMUNITY_URL', value: opts.communityUrl });
  }
  if (opts.releaseNotesUrl) {
    settings.push({ name: 'TWIN_RELEASE_NOTES_URL', value: opts.releaseNotesUrl });
  }
  if (opts.adminContacts) {
    settings.push({ name: 'TWIN_ADMIN_CONTACTS', value: opts.adminContacts });
  }

  await withTempJsonFile('twin-ext-settings', settings, (settingsFile) => {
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

  const target = {
    'tenant-id': opts.tenantId,
    'subscription-id': opts.subscriptionId,
    'resource-group': opts.resourceGroup,
    'web-app-name': opts.webAppName,
    'service-plan': opts.servicePlan,
    'storage-account': opts.storageAccount,
  };
  if (opts.stateFile) {
    try {
      writeFileSync(opts.stateFile, `${JSON.stringify(target, null, 2)}\n`, { flag: 'wx', mode: 0o600 });
    } catch (err) {
      throw new Error(`Relay provisioned but could not save --state-file: ${err.message}. Use explicit deploy flags.`);
    }
  }

  log('');
  log('==> DONE (External Single-Tenant Relay Provisioned)');
  log(`    Tenant ID:          ${opts.tenantId}`);
  log(`    Subscription ID:    ${opts.subscriptionId}`);
  log(`    Auth App ID:        ${appRegAppId}`);
  log(`    Portal UAMI Client: ${portalUami.clientId}`);
  log(`    Portal URL:         ${opts.publicUrl}/portal`);
  log(`    Bot Endpoint:       ${opts.publicUrl}/api/messages`);
  if (opts.stateFile) log(`    Deployment target:  ${opts.stateFile}`);
  log('');
  log('    Next (1) deploy twin-relay:');
  const flags = opts.stateFile
    ? '--state-file "<path-to-saved-json>" --plan-only'
    : Object.entries(target).map(([key, value]) => `--${key} ${value}`).join(' ');
  log(`      node twin-relay/scripts/deploy-external.mjs ${flags}`);
  log('    Next (2) connect local twin-main:');
  log(`      TWIN_RELAY_BOOTSTRAP_URL=${opts.publicUrl}`);
  log(`      TWIN_PORTAL_SCOPE=api://${appRegAppId}/.default`);

  return {
    tenantId: opts.tenantId,
    subscriptionId: opts.subscriptionId,
    appRegAppId,
    portalUamiClientId: portalUami.clientId,
    portalUamiPrincipalId: portalUami.principalId,
    storageAccount: opts.storageAccount,
    storageEndpoint,
    publicUrl: opts.publicUrl,
  };
}

if (isMainModule(import.meta.url)) {
  runProvisionExternal(process.argv.slice(2)).catch((err) => {
    console.error(err instanceof Error ? err.message : String(err));
    process.exit(1);
  });
}
