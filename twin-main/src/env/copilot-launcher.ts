// Copyright (c) Microsoft Corporation.
// Licensed under the MIT License.

// A parent Copilot process identifies its own runtime with these variables.
// Twin must select its SDK-paired installation, including after update/restart.
export const COPILOT_LAUNCHER_ENV_VARS = [
  'COPILOT_CLI_PATH',
  'COPILOT_CLI_BINARY_VERSION',
  'COPILOT_CLI_RESOLVED_DIST_DIR',
] as const;

const LAUNCHER_ENV_VARS_LOWER = new Set(COPILOT_LAUNCHER_ENV_VARS.map((k) => k.toLowerCase()));

export function stripCopilotLauncherEnv(
  env: NodeJS.ProcessEnv,
  caseInsensitive: boolean = process.platform === 'win32',
): void {
  if (!caseInsensitive) {
    for (const key of COPILOT_LAUNCHER_ENV_VARS) delete env[key];
    return;
  }
  for (const key of Object.keys(env)) {
    if (LAUNCHER_ENV_VARS_LOWER.has(key.toLowerCase())) delete env[key];
  }
}

stripCopilotLauncherEnv(process.env);
