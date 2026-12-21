// Copyright (c) Microsoft Corporation.
// Licensed under the MIT License.

export const NPM_REGISTRY_ENV = 'TWIN_NPM_REGISTRY';

const SAFE_REGISTRY_URL = /^https?:\/\/[A-Za-z0-9[][A-Za-z0-9._~:/[\]-]*$/;

/**
 * Resolve an optional Twin-scoped npm registry override from `TWIN_NPM_REGISTRY`.
 * Returns `undefined` when unset so npm uses the caller's existing npm settings
 * (`npm_config_registry`, `.npmrc`, or npm's default public registry).
 */
export function resolveTwinNpmRegistry(env: NodeJS.ProcessEnv = process.env): string | undefined {
  const raw = env[NPM_REGISTRY_ENV]?.trim();
  if (!raw) return undefined;
  let parsed: URL;
  try {
    parsed = new URL(raw);
  } catch {
    throw new Error(`Invalid ${NPM_REGISTRY_ENV} URL: ${raw}`);
  }
  if (parsed.protocol !== 'http:' && parsed.protocol !== 'https:') {
    throw new Error(`${NPM_REGISTRY_ENV} must use http:// or https:// (got ${parsed.protocol})`);
  }
  if (parsed.username || parsed.password) {
    throw new Error(`${NPM_REGISTRY_ENV} must not include embedded credentials`);
  }
  if (parsed.search || parsed.hash || !SAFE_REGISTRY_URL.test(parsed.href)) {
    throw new Error(`Invalid ${NPM_REGISTRY_ENV} URL: ${raw}`);
  }
  return parsed.href;
}

export function npmRegistryArgs(env: NodeJS.ProcessEnv = process.env): string[] {
  const registry = resolveTwinNpmRegistry(env);
  return registry ? [`--registry=${registry}`] : [];
}
