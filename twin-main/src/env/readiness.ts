// Copyright (c) Microsoft Corporation.
// Licensed under the MIT License.

// Shared environment-readiness check (#32). One reusable function that reports
// whether the toolchain twin-main depends on is actually authenticated — not
// just installed. Surfaced in the Settings Status card today; the same function
// can back an install/start gate later (the issue's broader scope).
//
// Each check returns a structured { ok, detail } so every caller renders the
// same status + remediation. Checks are independent and never throw.

import { execFile } from 'node:child_process';
import {
  copilotCliState, copilotRecoveryCommand, findPackageRoot, getLastInstallError,
  resolveCliVersion, sdkCompatibleCliRange,
} from '../agent/sdk-manager.js';
import { NPM_REGISTRY_ENV } from '../npm-registry.js';
import { getLogger } from '../log.js';
import {
  formatAuthFailure,
  InteractiveSignInRequired,
  type TokenSource,
} from '../auth/az-cli-source.js';
import type { ConfigPaths } from '../config.js';

const log = getLogger('readiness');

export interface ReadinessCheck {
  ok: boolean;
  /** Short human-readable status / remediation hint. */
  detail: string;
  /** Optional copy-pasteable recovery command (rendered as a code block in the
   *  Settings UI). Set when a self-service fix exists, e.g. a failed CLI
   *  install (issue #42). */
  recover?: string;
}

export interface EnvReadiness {
  copilot: ReadinessCheck;
  github: ReadinessCheck;
  azure: ReadinessCheck;
}

export interface ReadinessDeps {
  /** When configured, used to verify Azure token health (the real login state,
   *  not merely whether `az` is installed). Null before onboarding. */
  tokenSource?: TokenSource | null;
  /** Tenant for the fallback AzureCliCredential probe (pre-onboard). */
  tenantId?: string;
  /** The running bot's per-laptop config, shared with local dispatch. */
  configPaths?: ConfigPaths;
}

function run(cmd: string, args: string[], timeoutMs = 8000): Promise<{ code: number; out: string }> {
  return new Promise((resolve) => {
    execFile(cmd, args, { timeout: timeoutMs, windowsHide: true }, (err, stdout, stderr) => {
      const out = `${stdout ?? ''}${stderr ?? ''}`.trim();
      const code = err && typeof (err as { code?: number }).code === 'number'
        ? (err as { code: number }).code
        : err ? 1 : 0;
      resolve({ code, out });
    });
  });
}

async function checkCopilot(): Promise<ReadinessCheck> {
  try {
    const state = copilotCliState();
    if (state.installed) {
      return { ok: true, detail: 'installed' };
    }
    // Keep recovery on the same SDK-compatible installer as automatic repair.
    const fail = getLastInstallError();
    if (fail) {
      const recover = copilotRecoveryCommand(fail.pkgRoot);
      const hint =
        fail.npmCode?.toUpperCase() === 'E401'
          ? `Refresh credentials in \`~/.npmrc\` or set \`${NPM_REGISTRY_ENV}\` to an accessible npm registry/proxy, then run \`${recover}\``
          : fail.kind === 'connectivity'
            ? `Cannot reach npm registry — set \`${NPM_REGISTRY_ENV}\` to an approved npm registry/proxy or configure \`~/.npmrc\`, then run \`${recover}\``
            : `Recover: run \`${recover}\``;
      return {
        ok: false,
        detail: `not installed — last install failed (${fail.npmCode ?? 'error'} on ${fail.spec}). ${hint}`,
        recover,
      };
    }
    // No recorded install failure: in the P0 the throw comes from the SDK (not
    // sdk-manager), so getLastInstallError() stays null. Say WHICH layer is
    // missing — the loader package or the platform binary package — so the
    // Settings panel is actionable instead of a bare "not installed".
    const pkgRoot = findPackageRoot();
    const what =
      state.missing === 'version'
        ? `CLI ${state.version} does not match SDK-compatible version ${sdkCompatibleCliRange(pkgRoot) ?? resolveCliVersion(pkgRoot)}`
        : state.missing === 'platform'
        ? 'loader present but the platform binary package (@github/copilot-<platform>-<arch>) is missing/mismatched'
        : 'the @github/copilot loader package is missing';
    return {
      ok: false,
      detail:
        `not installed — ${what}; will self-heal (copy from a sibling install, else reinstall) ` +
        'on next boot/session',
      recover: copilotRecoveryCommand(pkgRoot),
    };
  } catch (err) {
    return { ok: false, detail: `check failed: ${(err as Error).message}` };
  }
}

async function checkGitHub(): Promise<ReadinessCheck> {
  const gh = process.platform === 'win32' ? 'gh.exe' : 'gh';
  try {
    const { code, out } = await run(gh, ['auth', 'status']);
    if (code === 0) {
      const acct = /Logged in to [^ ]+ account ([^ ]+)/i.exec(out)?.[1];
      return { ok: true, detail: acct ? `signed in as ${acct}` : 'authenticated' };
    }
    if (/not found|ENOENT/i.test(out)) {
      return { ok: false, detail: 'gh CLI not installed' };
    }
    return { ok: false, detail: 'not authenticated — run `gh auth login`' };
  } catch (err) {
    const msg = (err as Error).message;
    if (/ENOENT/i.test(msg)) return { ok: false, detail: 'gh CLI not installed' };
    return { ok: false, detail: `check failed: ${msg}` };
  }
}

async function checkAzure(deps: ReadinessDeps): Promise<ReadinessCheck> {
  // Preferred: the live token source twin-main uses to talk to the relay (native MSAL by default).
  if (deps.tokenSource) {
    try {
      const t = await deps.tokenSource.getToken();
      const ttlMin = Math.round((t.expiresAt - Date.now()) / 60000);
      const via = deps.tokenSource.lastPath === 'broker' ? ', via Microsoft sign-in'
        : deps.tokenSource.lastPath === 'az' ? ', via Azure CLI'
        : '';
      return { ok: true, detail: `${t.upn ?? 'signed in'} (token valid ~${ttlMin}m${via})` };
    } catch (err) {
      const summary = formatAuthFailure(err);
      if (err instanceof InteractiveSignInRequired) {
        return {
          ok: false,
          detail: `sign-in required — use the Sign in button or run \`twin auth login\`: ${summary}`,
          recover: 'twin auth login',
        };
      }
      return {
        ok: false,
        detail: `Microsoft Entra authentication failed — use the Sign in button or run \`twin auth login\`: ${summary}`,
        recover: 'twin auth login',
      };
    }
  }
  // Pre-onboard: native Microsoft sign-in starts once a bot bundle is imported.
  return { ok: true, detail: 'native Microsoft sign-in available after importing a bot bundle' };
}

/** Run all three checks in parallel. Never throws. */
export async function checkEnvReadiness(deps: ReadinessDeps = {}): Promise<EnvReadiness> {
  const [copilot, github, azure] = await Promise.all([
    checkCopilot(),
    checkGitHub(),
    checkAzure(deps),
  ]);
  log.info('[readiness] env check', {
    copilot: copilot.ok,
    github: github.ok,
    azure: azure.ok,
  });
  return { copilot, github, azure };
}
