#!/usr/bin/env node
// twin-relay/scripts/deploy-external.mjs
//
// Cross-platform (Windows/macOS/Linux) secretless deployment for external /
// self-hosted Twin Relay Web Apps. Uses AAD identity-based Run-From-Package
// by default (zero SAS tokens, zero storage keys, zero publishing credentials).

import { createHash, randomUUID } from 'node:crypto';
import {
  copyFileSync,
  existsSync,
  mkdirSync,
  readFileSync,
  rmSync,
  writeFileSync,
} from 'node:fs';
import { tmpdir } from 'node:os';
import { dirname, join } from 'node:path';
import { fileURLToPath } from 'node:url';
import {
  assertContainerName,
  assertGuid,
  assertHttpsOrigin,
  assertResourceName,
  assertStorageAccount,
  assertTableName,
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
  verifySubscriptionTenant,
  withRetry,
  withTempJsonFile,
} from '../../scripts/azure-deploy-common.mjs';

const __dirname = dirname(fileURLToPath(import.meta.url));
const RELAY_ROOT = join(__dirname, '..');
const SEMVER_RE = /^[0-9]+\.[0-9]+\.[0-9]+(?:-[a-zA-Z0-9.-]+)?$/;
const SHA256_RE = /^[a-fA-F0-9]{64}$/;
const INSTANCE_ID_RE = /^(0|[1-9][0-9]*)$/;
const FRESH_UPTIME_SEC = 240;

export const USAGE = `Usage: node twin-relay/scripts/deploy-external.mjs [options]

Target: --state-file <path> from provision-external.mjs or all six options below.
Explicit target values must match the file when both are supplied.
  --tenant-id <guid>               Target Microsoft Entra tenant ID
  --subscription-id <guid>         Target Azure subscription ID in --tenant-id
  --resource-group <name>          Resource Group containing the Web App and Service Plan
  --web-app-name <name>            Target App Service name
  --service-plan <name>            Expected App Service Plan name in --resource-group
  --storage-account <name>         Same-region OAuth-only Storage Account for packages

Optional options:
  --storage-resource-group <name>  Resource Group of --storage-account (default: --resource-group)
  --package-container <name>       Blob container for Run-From-Package zips (default: rfp-package)
  --environment <prod|test>        Expected TWIN_ENVIRONMENT label (default: prod)
  --instance-id <n>                Expected TWIN_INSTANCE_ID (default: 0)
  --skip-build                     Skip 'npm run bundle' (reuse existing dist-deploy/)
  --skip-npm-install               Skip automatic 'npm ci' when node_modules/ is absent
  --skip-rbac-check                Skip RBAC checks/grants (requires pre-granted roles)
  --use-one-deploy                 Fallback to 'az webapp deploy --type zip --clean true'
  --agent-artifact-source-url <u>  Pinned HTTPS origin to carry forward agent bundle from
  --expected-agent-version <ver>   Required with --agent-artifact-source-url
  --expected-agent-sha256 <hex>    Required with --agent-artifact-source-url
  --plan-only                      Print deterministic plan and exit without calling az
  -h, --help                       Show this help`;

const CLI_OPTIONS = {
  'state-file': { type: 'string' },
  'tenant-id': { type: 'string' },
  'subscription-id': { type: 'string' },
  'resource-group': { type: 'string' },
  'storage-resource-group': { type: 'string' },
  'web-app-name': { type: 'string' },
  'service-plan': { type: 'string' },
  'storage-account': { type: 'string' },
  'package-container': { type: 'string', default: 'rfp-package' },
  environment: { type: 'string', default: 'prod' },
  'instance-id': { type: 'string', default: '0' },
  'skip-build': { type: 'boolean', default: false },
  'skip-npm-install': { type: 'boolean', default: false },
  'skip-rbac-check': { type: 'boolean', default: false },
  'use-one-deploy': { type: 'boolean', default: false },
  'agent-artifact-source-url': { type: 'string', default: '' },
  'expected-agent-version': { type: 'string', default: '' },
  'expected-agent-sha256': { type: 'string', default: '' },
  'plan-only': { type: 'boolean', default: false },
};

function applyDeploymentTarget(raw) {
  const path = requireFlag(raw, 'state-file', 'state-file');
  const json = readFileSync(path, 'utf8');
  let target;
  try {
    target = JSON.parse(json);
  } catch {
    throw new Error('Invalid --state-file: expected JSON from provision-external.mjs');
  }
  const keys = ['tenant-id', 'subscription-id', 'resource-group', 'web-app-name', 'service-plan', 'storage-account'];
  if (!target || typeof target !== 'object' || Array.isArray(target) || Object.keys(target).length !== keys.length) {
    throw new Error('Invalid --state-file: expected exactly the six deployment target fields');
  }
  for (const key of keys) {
    if (typeof target[key] !== 'string' || !target[key].trim()) {
      throw new Error(`Invalid --state-file: expected a nonempty string for ${key}`);
    }
    if (raw[key] !== undefined && raw[key] !== target[key]) {
      throw new Error(`--${key} conflicts with --state-file`);
    }
    raw[key] = target[key];
  }
}

export function parseDeployExternalArgs(argv) {
  const raw = parseCli(argv, CLI_OPTIONS, USAGE);
  if (raw.help) return { help: true };
  if (raw['state-file'] !== undefined) applyDeploymentTarget(raw);

  const tenantId = assertGuid(requireFlag(raw, 'tenant-id', 'tenant-id'), 'tenant-id');
  const subscriptionId = assertGuid(
    requireFlag(raw, 'subscription-id', 'subscription-id'),
    'subscription-id',
  );
  const resourceGroup = assertResourceName(
    requireFlag(raw, 'resource-group', 'resource-group'),
    'resource-group',
  );
  const storageResourceGroup = assertResourceName(
    raw['storage-resource-group'] || resourceGroup,
    'storage-resource-group',
  );
  const webAppName = assertWebAppName(
    requireFlag(raw, 'web-app-name', 'web-app-name'),
    'web-app-name',
  );
  const servicePlan = assertResourceName(
    requireFlag(raw, 'service-plan', 'service-plan'),
    'service-plan',
  );
  const storageAccount = assertStorageAccount(
    requireFlag(raw, 'storage-account', 'storage-account'),
    'storage-account',
  );
  const packageContainer = assertContainerName(
    raw['package-container'] || 'rfp-package',
    'package-container',
  );

  const environment = String(raw.environment || 'prod').trim().toLowerCase();
  if (environment !== 'prod' && environment !== 'test') {
    throw new Error(`Invalid environment: ${raw.environment} (expected prod or test)`);
  }
  const instanceId = String(raw['instance-id'] ?? '0').trim();
  if (!INSTANCE_ID_RE.test(instanceId)) {
    throw new Error(`Invalid instance-id: ${instanceId} (expected canonical non-negative integer)`);
  }

  let agentArtifactSourceUrl = String(raw['agent-artifact-source-url'] ?? '').trim();
  const expectedAgentVersion = String(raw['expected-agent-version'] ?? '').trim();
  const expectedAgentSha256 = String(raw['expected-agent-sha256'] ?? '').trim();
  if (agentArtifactSourceUrl || expectedAgentVersion || expectedAgentSha256) {
    agentArtifactSourceUrl = assertHttpsOrigin(
      agentArtifactSourceUrl,
      'agent-artifact-source-url',
    );
    if (!SEMVER_RE.test(expectedAgentVersion) || !SHA256_RE.test(expectedAgentSha256)) {
      throw new Error(
        'Explicit agent-artifact-source-url requires valid --expected-agent-version and --expected-agent-sha256',
      );
    }
  }

  return {
    help: false,
    tenantId,
    subscriptionId,
    resourceGroup,
    storageResourceGroup,
    webAppName,
    servicePlan,
    storageAccount,
    packageContainer,
    environment,
    instanceId,
    skipBuild: Boolean(raw['skip-build']),
    skipNpmInstall: Boolean(raw['skip-npm-install']),
    skipRbacCheck: Boolean(raw['skip-rbac-check']),
    useOneDeploy: Boolean(raw['use-one-deploy']),
    agentArtifactSourceUrl,
    expectedAgentVersion,
    expectedAgentSha256,
    planOnly: Boolean(raw['plan-only']),
    publicUrl: `https://${webAppName}.azurewebsites.net`,
  };
}

function getSetting(settings, name) {
  return settings.find((entry) => entry?.name === name)?.value;
}

function resolveInstanceTableName(base, instanceId) {
  const name = instanceId === '0' ? base : `${base}I${instanceId}`;
  return assertTableName(name, 'table-name');
}

async function copyRelayAgentArtifact({
  baseUrl,
  destinationDir,
  expectedVersion,
  expectedSha256,
  fetchImpl,
  log,
}) {
  const metaRes = await fetchImpl(`${baseUrl}/agent/version.json`, {
    signal: AbortSignal.timeout(20_000),
  });
  if (!metaRes.ok) {
    throw new Error(`GET ${baseUrl}/agent/version.json returned HTTP ${metaRes.status}`);
  }
  const meta = await metaRes.json();
  if (
    typeof meta?.version !== 'string' ||
    typeof meta?.bundle !== 'string' ||
    !SEMVER_RE.test(meta.version) ||
    meta.bundle !== `twin-main-${meta.version}.zip`
  ) {
    throw new Error(`Invalid client artifact version/bundle metadata from ${baseUrl}`);
  }
  if (expectedVersion && meta.version !== expectedVersion) {
    throw new Error(
      `Client artifact version mismatch: expected ${expectedVersion}, source reports ${meta.version}`,
    );
  }
  if (expectedSha256 && String(meta.sha256 ?? '').toLowerCase() !== expectedSha256.toLowerCase()) {
    throw new Error('Client artifact metadata SHA256 mismatch');
  }
  if (meta.sha256 && (typeof meta.sha256 !== 'string' || !SHA256_RE.test(meta.sha256))) {
    throw new Error('Invalid client artifact SHA256');
  }

  const zipRes = await fetchImpl(`${baseUrl}/agent/${meta.bundle}`, {
    signal: AbortSignal.timeout(180_000),
  });
  if (!zipRes.ok) {
    throw new Error(`GET ${baseUrl}/agent/${meta.bundle} returned HTTP ${zipRes.status}`);
  }
  const bytes = Buffer.from(await zipRes.arrayBuffer());
  if (meta.sha256) {
    const actualSha = createHash('sha256').update(bytes).digest('hex');
    if (actualSha.toLowerCase() !== meta.sha256.toLowerCase()) {
      throw new Error('Downloaded client artifact SHA256 mismatch');
    }
  }
  writeFileSync(join(destinationDir, meta.bundle), bytes);
  writeFileSync(join(destinationDir, 'version.json'), JSON.stringify(meta, null, 2), 'utf8');
  log(
    `    + dist/public/agent/${meta.bundle} + version.json (v${meta.version}, read-only source ${baseUrl})`,
  );
}

async function ensureRelayTables({ az, opts, appSettings, sleep, log, retryDelayMs }) {
  const registryBackend = getSetting(appSettings, 'TWIN_REGISTRY_BACKEND');
  if (registryBackend !== 'table') {
    log('==> Skipping relay tables (TWIN_REGISTRY_BACKEND is not table)');
    return;
  }
  const endpoint = getSetting(appSettings, 'TWIN_TABLE_ENDPOINT');
  if (!endpoint) {
    throw new Error('TWIN_REGISTRY_BACKEND=table but TWIN_TABLE_ENDPOINT is unset');
  }
  const tableStorageAccount = new URL(endpoint).hostname.split('.')[0];
  if (!tableStorageAccount) {
    throw new Error('Could not derive storage account from TWIN_TABLE_ENDPOINT');
  }
  const baseTable = getSetting(appSettings, 'TWIN_TABLE_NAME') || 'registry';
  const tableNames = [
    ...new Set([
      resolveInstanceTableName(baseTable, opts.instanceId),
      resolveInstanceTableName('adminsettings', opts.instanceId),
      resolveInstanceTableName('conversationrefs', opts.instanceId),
      resolveInstanceTableName('presenceevents', opts.instanceId),
      assertTableName(`identityproviders${opts.environment}I${opts.instanceId}`, 'table-name'),
      resolveInstanceTableName(baseTable, '0'),
      'userroutes',
      'routeconfig',
      'userbypass',
    ]),
  ];

  const storageScope = az([
    'storage',
    'account',
    'show',
    '-g',
    opts.storageResourceGroup,
    '-n',
    tableStorageAccount,
    '--query',
    'id',
    '-o',
    'tsv',
  ]);
  if (!storageScope) {
    throw new Error(`Could not resolve table storage scope for ${tableStorageAccount}`);
  }

  if (!opts.skipRbacCheck) {
    const operatorOid = az(['ad', 'signed-in-user', 'show', '--query', 'id', '-o', 'tsv']);
    const assignments =
      az(
        [
          'role',
          'assignment',
          'list',
          '--scope',
          storageScope,
          '--include-inherited',
          '--role',
          'Storage Table Data Contributor',
          '-o',
          'json',
        ],
        { json: true },
      ) ?? [];
    const hasRole = assignments.some(
      (entry) => String(entry?.principalId ?? '').toLowerCase() === operatorOid.toLowerCase(),
    );
    if (!hasRole) {
      log('==> Granting Storage Table Data Contributor to signed-in deployer');
      az([
        'role',
        'assignment',
        'create',
        '--assignee-object-id',
        operatorOid,
        '--assignee-principal-type',
        'User',
        '--role',
        'Storage Table Data Contributor',
        '--scope',
        storageScope,
        '-o',
        'none',
      ]);
    }
  }

  const existingTables = new Set();
  let nextUrl = `https://management.azure.com${storageScope}/tableServices/default/tables?api-version=2023-05-01`;
  while (nextUrl) {
    const page = az(['rest', '--method', 'get', '--url', nextUrl, '-o', 'json'], {
      json: true,
    });
    for (const item of page?.value ?? []) {
      if (item?.name) existingTables.add(item.name);
    }
    nextUrl = page?.nextLink || '';
  }

  for (const table of tableNames) {
    if (existingTables.has(table)) {
      log(`==> Azure Table ${tableStorageAccount}/${table} already exists`);
      continue;
    }
    log(`==> Ensuring Azure Table ${tableStorageAccount}/${table} (AAD)`);
    await withRetry(
      `creating table ${table}`,
      () => {
        az([
          'storage',
          'table',
          'create',
          '--account-name',
          tableStorageAccount,
          '--name',
          table,
          '--auth-mode',
          'login',
          '-o',
          'none',
        ]);
      },
      { attempts: opts.skipRbacCheck ? 1 : 12, delayMs: retryDelayMs, sleep, log },
    );
  }

  if (opts.skipRbacCheck) return;

  let appPrincipalId = az([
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
  if (!appPrincipalId) {
    az(['webapp', 'identity', 'assign', '-g', opts.resourceGroup, '-n', opts.webAppName, '-o', 'none']);
    appPrincipalId = az([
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
  }
  const webAssignments =
    az(
      [
        'role',
        'assignment',
        'list',
        '--scope',
        storageScope,
        '--include-inherited',
        '--role',
        'Storage Table Data Contributor',
        '-o',
        'json',
      ],
      { json: true },
    ) ?? [];
  const hasWebRole = webAssignments.some(
    (entry) => String(entry?.principalId ?? '').toLowerCase() === appPrincipalId.toLowerCase(),
  );
  if (!hasWebRole) {
    az([
      'role',
      'assignment',
      'create',
      '--assignee-object-id',
      appPrincipalId,
      '--assignee-principal-type',
      'ServicePrincipal',
      '--role',
      'Storage Table Data Contributor',
      '--scope',
      storageScope,
      '-o',
      'none',
    ]);
  }
}

export async function runDeployExternal(argv, deps = {}) {
  const log = deps.log ?? console.log;
  const warn = deps.warn ?? console.warn;
  const sleep = deps.sleep ?? defaultSleep;
  const fetchImpl = deps.fetch ?? globalThis.fetch;
  const rootDir = deps.rootDir ?? RELAY_ROOT;
  const npmRunner = deps.runNpm ?? runNpm;
  const gitRunner = deps.runGit ?? runGit;
  const zipBuilder = deps.createZipArchive ?? createZipArchive;

  const opts = parseDeployExternalArgs(argv);
  if (opts.help) {
    log(USAGE);
    return { help: true };
  }

  const deployMode = opts.useOneDeploy ? 'OneDeploy' : 'RunFromPackage';
  log(
    `Target: tenant=${opts.tenantId}, subscription=${opts.subscriptionId}, ${opts.resourceGroup}/${opts.webAppName} (env=${opts.environment}, instance=${opts.instanceId})`,
  );
  log(`Expected service plan: ${opts.resourceGroup}/${opts.servicePlan}`);
  log(
    `Action: ensure target tables${opts.skipRbacCheck ? ' (skip RBAC checks/grants)' : '/RBAC'}; build=${!opts.skipBuild}; deploy=${deployMode}; restart selected app`,
  );
  log(
    `Package storage: ${opts.storageResourceGroup}/${opts.storageAccount}/${opts.packageContainer} (AAD token-only, zero SAS/keys)`,
  );
  if (opts.agentArtifactSourceUrl) {
    log(
      `Client artifact: GET ${opts.agentArtifactSourceUrl}/agent/version.json (version=${opts.expectedAgentVersion}, sha256=${opts.expectedAgentSha256})`,
    );
  }

  if (opts.planOnly) {
    return { planOnly: true, config: opts };
  }

  const az = deps.az ?? createAzRunner();
  const retryDelayMs = deps.retryDelayMs ?? 5_000;
  const healthPollDelayMs = deps.healthPollDelayMs ?? 2_000;
  const healthMaxAttempts = deps.healthMaxAttempts ?? 90;

  log(`==> Verifying active Azure CLI tenant for subscription ${opts.subscriptionId}`);
  verifySubscriptionTenant(az, opts.subscriptionId, opts.tenantId);

  const webApp = az(
    ['webapp', 'show', '-g', opts.resourceGroup, '-n', opts.webAppName, '-o', 'json'],
    { json: true },
  );
  const actualPlanId = String(webApp?.serverFarmId || webApp?.appServicePlanId || '');
  const expectedPlanSuffix = `/resourceGroups/${opts.resourceGroup}/providers/Microsoft.Web/serverfarms/${opts.servicePlan}`;
  if (!actualPlanId.toLowerCase().endsWith(expectedPlanSuffix.toLowerCase())) {
    throw new Error(
      `Target ${opts.resourceGroup}/${opts.webAppName} uses service plan ${actualPlanId}, expected ${expectedPlanSuffix}; no changes made`,
    );
  }
  const appRegionNorm = normalizeLocation(webApp?.location);
  if (!appRegionNorm) {
    throw new Error(`Could not resolve region for app '${opts.webAppName}'`);
  }

  const packageStorage = az(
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
    !String(packageStorage?.id ?? '')
      .toLowerCase()
      .endsWith(expectedStorageSuffix.toLowerCase()) ||
    packageStorage.allowSharedKeyAccess !== false ||
    packageStorage.defaultToOAuthAuthentication !== true ||
    packageStorage.allowBlobPublicAccess !== false ||
    packageStorage.minimumTlsVersion !== 'TLS1_2'
  ) {
    throw new Error('Exact package storage mismatch or unsafe configuration; no changes made');
  }
  if (normalizeLocation(packageStorage.location) !== appRegionNorm) {
    throw new Error(
      `Package storage '${opts.storageAccount}' is in region '${packageStorage.location}' but app '${opts.webAppName}' is in '${appRegionNorm}' - same-region storage is required`,
    );
  }

  const appSettings =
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
  const configuredTenant = getSetting(appSettings, 'TWIN_AAD_TENANT_ID');
  if (configuredTenant && configuredTenant.toLowerCase() !== opts.tenantId.toLowerCase()) {
    throw new Error(
      `Target app TWIN_AAD_TENANT_ID=${configuredTenant} does not match --tenant-id ${opts.tenantId}`,
    );
  }
  const configuredEnv = getSetting(appSettings, 'TWIN_ENVIRONMENT');
  if (configuredEnv && configuredEnv.toLowerCase() !== opts.environment) {
    throw new Error(
      `Target app TWIN_ENVIRONMENT=${configuredEnv} does not match --environment ${opts.environment}`,
    );
  }
  const configuredInstance = getSetting(appSettings, 'TWIN_INSTANCE_ID') || '0';
  if (configuredInstance !== opts.instanceId) {
    throw new Error(
      `Target app TWIN_INSTANCE_ID=${configuredInstance} does not match --instance-id ${opts.instanceId}`,
    );
  }

  if (!opts.skipNpmInstall && !existsSync(join(rootDir, 'node_modules'))) {
    log('==> npm ci (no node_modules/ yet)');
    npmRunner(['ci', '--no-audit', '--no-fund'], { cwd: rootDir });
  }

  await ensureRelayTables({ az, opts, appSettings, sleep, log, retryDelayMs });

  if (!opts.skipBuild) {
    log('==> Bundling relay (esbuild single-file -> dist-deploy/)');
    npmRunner(['run', 'bundle'], { cwd: rootDir });
  }

  const shortSha = gitRunner(['rev-parse', '--short', 'HEAD'], {
    cwd: rootDir,
    allowFailure: true,
  });
  const dirty = gitRunner(['status', '--porcelain'], { cwd: rootDir, allowFailure: true });
  const buildSha = shortSha ? (dirty ? `${shortSha}-dirty` : shortSha) : 'unknown';
  const builtAt = new Date().toISOString().replace(/\.\d{3}Z$/, 'Z');
  const deploymentId = (deps.randomUUID ?? randomUUID)().replaceAll('-', '');

  const distDeployDir = join(rootDir, 'dist-deploy');
  mkdirSync(distDeployDir, { recursive: true });
  writeFileSync(
    join(distDeployDir, 'deploy-marker.json'),
    JSON.stringify({ buildSha, builtAt, deploymentId }, null, 2),
    'utf8',
  );
  log(`==> Build marker: BUILD_SHA=${buildSha} BUILT_AT=${builtAt} DEPLOYMENT_ID=${deploymentId}`);

  const publicDir = join(distDeployDir, 'public');
  const publicAgentDir = join(publicDir, 'agent');
  mkdirSync(publicAgentDir, { recursive: true });
  const twinMainScripts = join(rootDir, '..', 'twin-main', 'scripts');
  for (const scriptName of ['install.ps1', 'install.sh', 'uninstall.ps1']) {
    const src = join(twinMainScripts, scriptName);
    if (existsSync(src)) {
      copyFileSync(src, join(publicDir, scriptName));
    }
  }

  const artifactSource = opts.agentArtifactSourceUrl || opts.publicUrl;
  try {
    await copyRelayAgentArtifact({
      baseUrl: artifactSource,
      destinationDir: publicAgentDir,
      expectedVersion: opts.expectedAgentVersion,
      expectedSha256: opts.expectedAgentSha256,
      fetchImpl,
      log,
    });
  } catch (err) {
    if (opts.agentArtifactSourceUrl) {
      throw new Error(
        `Client artifact staging failed from pinned source ${opts.agentArtifactSourceUrl}: ${err instanceof Error ? err.message : String(err)}`,
      );
    }
    warn(
      `    could not carry forward live agent bundle (${err instanceof Error ? err.message : String(err)}); continuing`,
    );
  }

  const zipPath = join(tmpdir(), `twin-relay-deploy-${deploymentId}.zip`);
  rmSync(zipPath, { force: true });
  log('==> Creating POSIX-path deploy zip');
  const zipInfo = zipBuilder(
    [
      { dir: distDeployDir, prefix: 'dist' },
      { file: join(rootDir, 'package.json'), entry: 'package.json' },
    ],
    zipPath,
  );
  log(`    zip = ${(zipInfo.sizeBytes / (1024 * 1024)).toFixed(1)} MB (${zipInfo.fileCount} files)`);

  let previousRfp = null;
  if (!opts.useOneDeploy) {
    log(
      `==> Run-From-Package: uploading zip to blob ${opts.storageAccount}/${opts.packageContainer} (AAD)`,
    );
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
    const blobName = `${opts.webAppName}-${buildSha}-${deploymentId}.zip`;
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
      blobName,
      '-f',
      zipPath,
      '--overwrite',
      '-o',
      'none',
    ]);

    let appPrincipalId = az([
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
    if (!appPrincipalId) {
      if (opts.skipRbacCheck) {
        throw new Error(
          'skip-rbac-check requires an existing Web App System-Assigned Identity',
        );
      }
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
      appPrincipalId = az([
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
    }

    if (!opts.skipRbacCheck) {
      const readerAssignments =
        az(
          [
            'role',
            'assignment',
            'list',
            '--scope',
            packageStorage.id,
            '--include-inherited',
            '--role',
            'Storage Blob Data Reader',
            '-o',
            'json',
          ],
          { json: true },
        ) ?? [];
      const hasReader = readerAssignments.some(
        (entry) => String(entry?.principalId ?? '').toLowerCase() === appPrincipalId.toLowerCase(),
      );
      if (!hasReader) {
        az([
          'role',
          'assignment',
          'create',
          '--assignee-object-id',
          appPrincipalId,
          '--assignee-principal-type',
          'ServicePrincipal',
          '--role',
          'Storage Blob Data Reader',
          '--scope',
          packageStorage.id,
          '-o',
          'none',
        ]);
      }
    }

    previousRfp = getSetting(appSettings, 'WEBSITE_RUN_FROM_PACKAGE') || '';
    const pkgUrl = `https://${opts.storageAccount}.blob.core.windows.net/${opts.packageContainer}/${blobName}`;
    const rfpSettings = [
      { name: 'WEBSITE_RUN_FROM_PACKAGE', value: pkgUrl },
      { name: 'WEBSITE_RUN_FROM_PACKAGE_BLOB_MI_RESOURCE_ID', value: 'SystemAssigned' },
      { name: 'TWIN_ENVIRONMENT', value: opts.environment },
    ];
    await withTempJsonFile('twin-rfp-settings', rfpSettings, (settingsFile) => {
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
  } else {
    const existingRfp = getSetting(appSettings, 'WEBSITE_RUN_FROM_PACKAGE');
    if (existingRfp) {
      az([
        'webapp',
        'config',
        'appsettings',
        'delete',
        '-g',
        opts.resourceGroup,
        '-n',
        opts.webAppName,
        '--setting-names',
        'WEBSITE_RUN_FROM_PACKAGE',
        '-o',
        'none',
      ]);
    }
    az([
      'webapp',
      'deploy',
      '--name',
      opts.webAppName,
      '--resource-group',
      opts.resourceGroup,
      '--src-path',
      zipPath,
      '--type',
      'zip',
      '--clean',
      'true',
      '--async',
      'true',
      '--track-status',
      'false',
      '-o',
      'none',
    ]);
    await withTempJsonFile(
      'twin-onedeploy-settings',
      [{ name: 'TWIN_ENVIRONMENT', value: opts.environment }],
      (settingsFile) => {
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
      },
    );
  }

  // Clear deprecated persistent cookie secret if present on an older deployment.
  if (appSettings.some((entry) => entry?.name === 'TWIN_COOKIE_SECRET')) {
    log('==> Removing deprecated TWIN_COOKIE_SECRET app setting');
    az([
      'webapp',
      'config',
      'appsettings',
      'delete',
      '-g',
      opts.resourceGroup,
      '-n',
      opts.webAppName,
      '--setting-names',
      'TWIN_COOKIE_SECRET',
      '-o',
      'none',
    ]);
  }

  log('==> Setting startup command and restarting Web App');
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
    '--min-tls-version',
    '1.2',
    '--ftps-state',
    'Disabled',
    '-o',
    'none',
  ]);
  az(['webapp', 'restart', '-g', opts.resourceGroup, '-n', opts.webAppName, '-o', 'none']);

  const healthUrl = `${opts.publicUrl}/api/health`;
  log(`==> Waiting for ${healthUrl} to report DEPLOYMENT_ID=${deploymentId}`);
  let healthy = false;
  for (let i = 0; i < healthMaxAttempts; i++) {
    try {
      const res = await fetchImpl(healthUrl, { signal: AbortSignal.timeout(5_000) });
      if (res.ok) {
        const body = await res.json();
        const isFresh =
          body.status === 'ok' &&
          body.deploymentId === deploymentId &&
          body.buildSha === buildSha &&
          typeof body.uptime === 'number' &&
          body.uptime < FRESH_UPTIME_SEC;
        if (isFresh) {
          log(
            `    NEW worker live (deployment=${body.deploymentId}, sha=${body.buildSha}, uptime=${body.uptime.toFixed(1)}s)`,
          );
          healthy = true;
          break;
        }
      }
    } catch {
      // Cold-start/recycle window; retry.
    }
    if (i + 1 < healthMaxAttempts) await sleep(healthPollDelayMs);
  }

  if (!healthy) {
    if (!opts.useOneDeploy) {
      warn('Health check failed; restoring previous WEBSITE_RUN_FROM_PACKAGE before failing.');
      if (previousRfp) {
        await withTempJsonFile(
          'twin-rfp-rollback',
          [{ name: 'WEBSITE_RUN_FROM_PACKAGE', value: previousRfp }],
          (rollbackFile) => {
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
              `@${rollbackFile}`,
              '-o',
              'none',
            ]);
          },
        );
      } else {
        az([
          'webapp',
          'config',
          'appsettings',
          'delete',
          '-g',
          opts.resourceGroup,
          '-n',
          opts.webAppName,
          '--setting-names',
          'WEBSITE_RUN_FROM_PACKAGE',
          '-o',
          'none',
        ]);
      }
      az(['webapp', 'restart', '-g', opts.resourceGroup, '-n', opts.webAppName, '-o', 'none']);
    }
    throw new Error(
      `/api/health did not report package DEPLOYMENT_ID=${deploymentId} on a fresh worker; package retained at ${zipPath}`,
    );
  }

  rmSync(zipPath, { force: true });
  log('');
  log('==> DONE');
  log(`    Portal: ${opts.publicUrl}/portal`);
  log(`    Health: ${healthUrl}`);

  return { deploymentId, buildSha, publicUrl: opts.publicUrl, deployMode };
}

if (isMainModule(import.meta.url)) {
  runDeployExternal(process.argv.slice(2)).catch((err) => {
    console.error(err instanceof Error ? err.message : String(err));
    process.exit(1);
  });
}
