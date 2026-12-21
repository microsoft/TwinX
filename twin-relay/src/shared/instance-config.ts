// Copyright (c) Microsoft Corporation.
// Licensed under the MIT License.

const DISABLED_SETTING_VALUES = new Set(['off', 'none', 'false', '0']);

/** Optional memorable HTTPS portal short link (e.g. `https://twin.contoso.example`). */
export function resolvePortalShortlink(env: NodeJS.ProcessEnv = process.env): string | undefined {
  const value = env.TWIN_PORTAL_SHORTLINK?.trim() ?? '';
  if (!value || DISABLED_SETTING_VALUES.has(value.toLowerCase())) return undefined;
  if (!URL.canParse(value)) return undefined;
  const parsed = new URL(value);
  if (parsed.protocol !== 'https:' || parsed.username || parsed.password) return undefined;
  return parsed.href;
}

export function isTestEnvironment(env: NodeJS.ProcessEnv = process.env): boolean {
  return env.TWIN_ENVIRONMENT?.trim().toLowerCase() === 'test';
}

/** Logical instance zero keeps the original storage namespace. */
export function getInstanceId(env: NodeJS.ProcessEnv = process.env): string {
  const id = env.TWIN_INSTANCE_ID ?? '';
  if (id === '') return '0';
  if (!/^(0|[1-9][0-9]*)$/.test(id)) {
    throw new Error('TWIN_INSTANCE_ID must be empty, 0, or a canonical positive integer');
  }
  return id;
}

export function instanceTableName(base: string, env: NodeJS.ProcessEnv = process.env): string {
  if (typeof base !== 'string' || !base) throw new Error('Azure Table base name is required');
  const id = getInstanceId(env);
  const name = id === '0' ? base : `${base}I${id}`;
  if (!/^[A-Za-z][A-Za-z0-9]{2,62}$/.test(name)) {
    throw new Error(`Invalid Azure Table name: ${name} (3–63 alphanumeric characters, starting with a letter)`);
  }
  return name;
}
