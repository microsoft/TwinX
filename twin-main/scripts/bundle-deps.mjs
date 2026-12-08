import { existsSync, readdirSync, readFileSync, realpathSync, writeFileSync } from 'node:fs';
import { join, resolve } from 'node:path';
import { fileURLToPath } from 'node:url';

const CLI_PACKAGE = '@github/copilot';

function isCliPath(pkgPath) {
  return pkgPath === 'node_modules/@github/copilot' || pkgPath.startsWith('node_modules/@github/copilot-');
}

function isSdkPlatformPath(pkgPath) {
  return pkgPath.startsWith('node_modules/@microsoft/copilot-sdk-');
}

export function matchesPlatformList(list, value) {
  if (!Array.isArray(list) || list.length === 0) return true;
  const negated = list.filter((item) => item.startsWith('!'));
  const positive = list.filter((item) => !item.startsWith('!'));
  if (negated.some((item) => item.slice(1) === value)) return false;
  return positive.length === 0 || positive.includes(value);
}

function resolveLockedDep(packages, fromPath, depName) {
  let cur = fromPath;
  while (true) {
    const candidate = cur ? `${cur}/node_modules/${depName}` : `node_modules/${depName}`;
    if (Object.prototype.hasOwnProperty.call(packages, candidate)) return candidate;
    if (!cur) return null;
    const idx = cur.lastIndexOf('/node_modules/');
    cur = idx === -1 ? '' : cur.slice(0, idx);
  }
}

function collectReachable(packages, seeds, { includeDev = false } = {}) {
  const visited = new Set();
  const queue = [];
  for (const [pkgPath, entry] of seeds) {
    if (!entry || visited.has(pkgPath)) continue;
    visited.add(pkgPath);
    queue.push([pkgPath, entry]);
  }
  while (queue.length > 0) {
    const [curPath, entry] = queue.shift();
    const depNames = new Set([
      ...Object.keys(entry.dependencies ?? {}),
      ...Object.keys(entry.optionalDependencies ?? {}),
      ...Object.keys(entry.peerDependencies ?? {}),
    ]);
    for (const depName of depNames) {
      const target = resolveLockedDep(packages, curPath, depName);
      if (!target || visited.has(target)) continue;
      const targetEntry = packages[target];
      if (!targetEntry) continue;
      if (!includeDev && (targetEntry.dev || targetEntry.devOptional)) continue;
      visited.add(target);
      queue.push([target, targetEntry]);
    }
    const bundlePrefix = curPath ? `${curPath}/node_modules/` : 'node_modules/';
    for (const [k, v] of Object.entries(packages)) {
      if (k.startsWith(bundlePrefix) && v?.inBundle && !visited.has(k)) {
        if (!includeDev && (v.dev || v.devOptional)) continue;
        visited.add(k);
        queue.push([k, v]);
      }
    }
  }
  return visited;
}

export function prepareStagedManifests(sourcePkg, sourceLock) {
  if (!sourcePkg || typeof sourcePkg !== 'object') {
    throw new Error('Invalid source package.json.');
  }
  if (!sourceLock || sourceLock.lockfileVersion !== 3 || !sourceLock.packages || !sourceLock.packages['']) {
    throw new Error('Source package-lock.json must be lockfileVersion 3 with a root packages[""] entry.');
  }
  if (sourceLock.version !== sourcePkg.version || sourceLock.packages[''].version !== sourcePkg.version) {
    throw new Error(
      `Source package.json (${sourcePkg.version}) and package-lock.json (${sourceLock.version} / ${sourceLock.packages[''].version}) versions do not match.`,
    );
  }

  // Match the distribution manifest contract verified by consume-main-package.ps1.
  const stagedPkg = structuredClone(sourcePkg);
  stagedPkg.twinOptionalDeps = { ...(stagedPkg.twinOptionalDeps ?? {}) };
  if (stagedPkg.dependencies && Object.prototype.hasOwnProperty.call(stagedPkg.dependencies, CLI_PACKAGE)) {
    stagedPkg.twinOptionalDeps[CLI_PACKAGE] = stagedPkg.dependencies[CLI_PACKAGE];
    delete stagedPkg.dependencies[CLI_PACKAGE];
  }
  delete stagedPkg.devDependencies;
  stagedPkg.scripts = { start: 'node dist/index.js' };
  stagedPkg.private = false;

  const sourcePackages = sourceLock.packages;
  const stagedRoot = structuredClone(sourcePackages['']);
  if (stagedRoot.dependencies && Object.prototype.hasOwnProperty.call(stagedRoot.dependencies, CLI_PACKAGE)) {
    delete stagedRoot.dependencies[CLI_PACKAGE];
  }
  delete stagedRoot.devDependencies;

  // Keep only non-dev entries reachable from the patched root so `npm ci --omit=dev`
  // preserves exact locked versions/integrity without pulling the split-out CLI.
  const reachable = collectReachable(sourcePackages, [['', stagedRoot]]);
  const stagedPackages = { '': stagedRoot };
  for (const key of Object.keys(sourcePackages)) {
    if (key && reachable.has(key)) {
      stagedPackages[key] = sourcePackages[key];
    }
  }

  const stagedLock = {
    ...sourceLock,
    packages: stagedPackages,
  };

  return {
    stagedPkg,
    stagedLock,
    cliVersion: stagedPkg.twinOptionalDeps[CLI_PACKAGE] ?? null,
  };
}

function collectInstalledPackages(nodeModulesDir, prefix = 'node_modules', result = new Map()) {
  if (!existsSync(nodeModulesDir)) return result;
  for (const dirent of readdirSync(nodeModulesDir, { withFileTypes: true })) {
    if (!dirent.isDirectory() || dirent.name.startsWith('.')) continue;
    if (dirent.name.startsWith('@')) {
      const scopeDir = join(nodeModulesDir, dirent.name);
      for (const scoped of readdirSync(scopeDir, { withFileTypes: true })) {
        if (!scoped.isDirectory() || scoped.name.startsWith('.')) continue;
        const pkgDir = join(scopeDir, scoped.name);
        const relPath = `${prefix}/${dirent.name}/${scoped.name}`;
        recordInstalledPackage(pkgDir, relPath, result);
      }
      continue;
    }
    const pkgDir = join(nodeModulesDir, dirent.name);
    const relPath = `${prefix}/${dirent.name}`;
    recordInstalledPackage(pkgDir, relPath, result);
  }
  return result;
}

function recordInstalledPackage(pkgDir, relPath, result) {
  const pkgJsonPath = join(pkgDir, 'package.json');
  if (existsSync(pkgJsonPath)) {
    const pkg = JSON.parse(readFileSync(pkgJsonPath, 'utf8'));
    result.set(relPath, pkg.version ?? null);
  }
  const nestedNodeModules = join(pkgDir, 'node_modules');
  if (existsSync(nestedNodeModules)) {
    collectInstalledPackages(nestedNodeModules, `${relPath}/node_modules`, result);
  }
}

export function verifyStagedDependencies(
  stageDir,
  sourceLock,
  { platform = process.platform, arch = process.arch } = {},
) {
  if (!sourceLock || sourceLock.lockfileVersion !== 3 || !sourceLock.packages || !sourceLock.packages['']) {
    throw new Error('Source package-lock.json must be lockfileVersion 3 with a root packages[""] entry.');
  }

  const sourcePackages = sourceLock.packages;
  const stagedPkgPath = join(stageDir, 'package.json');
  const stagedLockPath = join(stageDir, 'package-lock.json');
  if (!existsSync(stagedPkgPath) || !existsSync(stagedLockPath)) {
    throw new Error('Staged package.json or package-lock.json is missing.');
  }
  const stagedPkg = JSON.parse(readFileSync(stagedPkgPath, 'utf8'));
  const stagedLock = JSON.parse(readFileSync(stagedLockPath, 'utf8'));

  if (
    stagedLock.version !== sourceLock.version ||
    stagedLock.packages?.['']?.version !== sourceLock.version ||
    stagedLock.name !== stagedPkg.name
  ) {
    throw new Error('Staged package-lock.json root metadata does not match source lockfile.');
  }
  const stagedRootDeps = stagedLock.packages[''].dependencies ?? {};
  const stagedPkgDeps = stagedPkg.dependencies ?? {};
  const byKey = (a, b) => (a[0] < b[0] ? -1 : a[0] > b[0] ? 1 : 0);
  if (
    JSON.stringify(Object.entries(stagedRootDeps).sort(byKey)) !==
    JSON.stringify(Object.entries(stagedPkgDeps).sort(byKey))
  ) {
    throw new Error('Staged package-lock.json root dependencies do not match staged package.json.');
  }
  for (const [key, entry] of Object.entries(stagedLock.packages)) {
    if (!key) continue;
    const srcEntry = sourcePackages[key];
    if (!srcEntry || entry.version !== srcEntry.version) {
      throw new Error(
        `Staged lockfile entry drifted for ${key}: staged=${entry?.version ?? 'missing'}, source=${srcEntry?.version ?? 'missing'}`,
      );
    }
  }

  const patchedRoot = structuredClone(sourcePackages['']);
  if (patchedRoot.dependencies) delete patchedRoot.dependencies[CLI_PACKAGE];
  delete patchedRoot.devDependencies;

  const reachableProd = collectReachable(sourcePackages, [['', patchedRoot]]);
  const cliSeedPath = `node_modules/${CLI_PACKAGE}`;
  const reachableCli = sourcePackages[cliSeedPath]
    ? collectReachable(sourcePackages, [[cliSeedPath, sourcePackages[cliSeedPath]]])
    : new Set();

  const expectedShipped = new Map();
  const omitted = {
    cliSplit: [],
    sdkPlatformRuntime: [],
    otherPlatformOptional: [],
    dev: [],
  };
  const unaccounted = [];

  for (const [pkgPath, entry] of Object.entries(sourcePackages)) {
    if (!pkgPath) continue;
    if (entry.dev || entry.devOptional) {
      omitted.dev.push(pkgPath);
      continue;
    }
    if (!reachableProd.has(pkgPath)) {
      if (isCliPath(pkgPath) || reachableCli.has(pkgPath)) {
        omitted.cliSplit.push(pkgPath);
      } else {
        unaccounted.push(pkgPath);
      }
      continue;
    }
    if (isSdkPlatformPath(pkgPath)) {
      omitted.sdkPlatformRuntime.push(pkgPath);
      continue;
    }
    if (
      entry.optional &&
      !(matchesPlatformList(entry.os, platform) && matchesPlatformList(entry.cpu, arch))
    ) {
      omitted.otherPlatformOptional.push(pkgPath);
      continue;
    }
    expectedShipped.set(pkgPath, entry.version);
  }

  const installed = collectInstalledPackages(join(stageDir, 'node_modules'));
  const missing = [];
  const mismatched = [];
  const unexpected = [];

  for (const [pkgPath, expectedVersion] of expectedShipped) {
    if (!installed.has(pkgPath)) {
      missing.push(`${pkgPath}@${expectedVersion}`);
      continue;
    }
    const actualVersion = installed.get(pkgPath);
    if (actualVersion !== expectedVersion) {
      mismatched.push(`${pkgPath}: expected ${expectedVersion}, got ${actualVersion}`);
    }
  }

  for (const [pkgPath, actualVersion] of installed) {
    if (!expectedShipped.has(pkgPath)) {
      unexpected.push(`${pkgPath}@${actualVersion}`);
    }
  }

  if (unaccounted.length || missing.length || mismatched.length || unexpected.length) {
    const details = [];
    if (unaccounted.length) details.push(`unaccounted source-lock entries (${unaccounted.length}): ${unaccounted.slice(0, 10).join(', ')}`);
    if (missing.length) details.push(`missing locked prod packages (${missing.length}): ${missing.slice(0, 10).join(', ')}`);
    if (mismatched.length) details.push(`version drift (${mismatched.length}): ${mismatched.slice(0, 10).join(', ')}`);
    if (unexpected.length) details.push(`unexpected installed packages (${unexpected.length}): ${unexpected.slice(0, 10).join(', ')}`);
    throw new Error(`Bundle dependency verification failed: ${details.join('; ')}`);
  }

  return {
    shippedCount: expectedShipped.size,
    omitted: {
      cliSplit: omitted.cliSplit.length,
      sdkPlatformRuntime: omitted.sdkPlatformRuntime.length,
      otherPlatformOptional: omitted.otherPlatformOptional.length,
      dev: omitted.dev.length,
    },
  };
}

function runCli(argv) {
  const [command, sourceDir, stageDir, platform, arch] = argv;
  if (!command || !sourceDir || !stageDir) {
    throw new Error('Usage: node bundle-deps.mjs <prepare|verify> <sourceDir> <stageDir> [platform] [arch]');
  }
  const sourcePkg = JSON.parse(readFileSync(join(sourceDir, 'package.json'), 'utf8'));
  const sourceLock = JSON.parse(readFileSync(join(sourceDir, 'package-lock.json'), 'utf8'));

  if (command === 'prepare') {
    const { stagedPkg, stagedLock, cliVersion } = prepareStagedManifests(sourcePkg, sourceLock);
    writeFileSync(join(stageDir, 'package.json'), JSON.stringify(stagedPkg, null, 2));
    writeFileSync(join(stageDir, 'package-lock.json'), JSON.stringify(stagedLock, null, 2));
    console.log(
      `  prepared locked stage manifests (copilot CLI -> twinOptionalDeps@${cliVersion}, ${Object.keys(stagedLock.packages).length - 1} locked entries)`,
    );
    return;
  }

  if (command === 'verify') {
    const summary = verifyStagedDependencies(stageDir, sourceLock, {
      platform: platform || process.platform,
      arch: arch || process.arch,
    });
    const { shippedCount, omitted } = summary;
    console.log(
      `  verified ${shippedCount} shipped prod packages match source package-lock.json ` +
        `(omitted: ${omitted.cliSplit} CLI split, ${omitted.sdkPlatformRuntime} SDK platform runtime, ` +
        `${omitted.otherPlatformOptional} non-${platform || process.platform}-${arch || process.arch} optional, ${omitted.dev} dev)`,
    );
    return;
  }

  throw new Error(`Unknown command: ${command}`);
}

const isMain =
  Boolean(process.argv[1]) &&
  existsSync(resolve(process.argv[1])) &&
  realpathSync(resolve(process.argv[1])) === realpathSync(fileURLToPath(import.meta.url));
if (isMain) {
  try {
    runCli(process.argv.slice(2));
  } catch (err) {
    console.error(`bundle-deps: ${err.message}`);
    process.exit(1);
  }
}
