// Copyright (c) Microsoft Corporation.
// Licensed under the MIT License.

import { execFile } from 'node:child_process';

const CACHE_MS = 2 * 60_000;
const ERROR_CACHE_MS = 30_000;
const GH_TIMEOUT_MS = 8_000;
const MAX_SAMPLE_AGE_MS = 48 * 60 * 60_000;

export type CopilotQuotaStatus = 'healthy' | 'risk' | 'exhausted' | 'unlimited' | 'unavailable';

export interface CopilotQuota {
  status: CopilotQuotaStatus;
  account?: string;
  creditsUsed?: number;
  entitlement?: number;
  percentUsed?: number;
  resetAt?: string;
  forecastAt?: string;
  asOf?: string;
  overagePermitted?: boolean;
  detail?: string;
}

type GhRunner = (endpoint: string, jq?: string) => Promise<string>;

function runGh(endpoint: string, jq?: string): Promise<string> {
  const gh = process.platform === 'win32' ? 'gh.exe' : 'gh';
  const args = ['api', endpoint];
  if (jq) args.push('--jq', jq);
  return new Promise((resolve, reject) => {
    execFile(gh, args, {
      timeout: GH_TIMEOUT_MS,
      maxBuffer: 1024 * 1024,
      windowsHide: true,
      shell: false,
    }, (error, stdout, stderr) => {
      if (error) {
        reject(new Error(`${stderr || error.message}`.trim().slice(0, 240)));
        return;
      }
      resolve(stdout.trim());
    });
  });
}

function previousMonth(reset: Date): Date {
  const year = reset.getUTCFullYear();
  const month = reset.getUTCMonth() - 1;
  const lastDay = new Date(Date.UTC(year, month + 1, 0)).getUTCDate();
  return new Date(Date.UTC(
    year,
    month,
    Math.min(reset.getUTCDate(), lastDay),
    reset.getUTCHours(),
    reset.getUTCMinutes(),
    reset.getUTCSeconds(),
    reset.getUTCMilliseconds(),
  ));
}

function finiteNonNegative(value: unknown): value is number {
  return typeof value === 'number' && Number.isFinite(value) && value >= 0;
}

/** Validate the unstable internal response and project from its precise UTC sample time. */
export function projectCopilotQuota(raw: unknown, account: string, nowMs = Date.now()): CopilotQuota {
  if (!account.trim()) throw new Error('GitHub account identity unavailable');
  if (!raw || typeof raw !== 'object') throw new Error('invalid quota response');
  const root = raw as Record<string, unknown>;
  const snapshots = root.quota_snapshots;
  const premium = snapshots && typeof snapshots === 'object'
    ? (snapshots as Record<string, unknown>).premium_interactions
    : null;
  if (!premium || typeof premium !== 'object') throw new Error('premium AI credit entitlement unavailable');
  const q = premium as Record<string, unknown>;

  if (q.unlimited === true) {
    return { status: 'unlimited', account, detail: 'Unlimited premium AI credits' };
  }
  const used = q.credits_used;
  const entitlement = q.entitlement;
  const resetText = typeof root.quota_reset_date_utc === 'string' ? root.quota_reset_date_utc : '';
  const sampleText = typeof q.timestamp_utc === 'string' ? q.timestamp_utc : '';
  const reset = new Date(resetText);
  const sample = new Date(sampleText);
  if (!finiteNonNegative(used) || !finiteNonNegative(entitlement) || entitlement === 0
      || !Number.isFinite(reset.getTime()) || !Number.isFinite(sample.getTime())) {
    throw new Error('invalid premium AI credit quota data');
  }

  const start = previousMonth(reset);
  const elapsed = sample.getTime() - start.getTime();
  const duration = reset.getTime() - start.getTime();
  if (elapsed < 0 || elapsed > duration || duration <= 0 || (used > 0 && elapsed === 0)
      || nowMs < start.getTime() || nowMs >= reset.getTime()
      || sample.getTime() > nowMs + 5 * 60_000 || nowMs - sample.getTime() > MAX_SAMPLE_AGE_MS) {
    throw new Error('quota sample is outside the current UTC billing month');
  }

  const percentUsed = used / entitlement * 100;
  let status: CopilotQuotaStatus = 'healthy';
  let forecastAt: string | undefined;
  if (used >= entitlement) {
    status = 'exhausted';
  } else if (used > 0) {
    const forecastMs = start.getTime() + elapsed * entitlement / used;
    if (forecastMs < reset.getTime()) {
      status = 'risk';
      forecastAt = new Date(forecastMs).toISOString();
    }
  }

  return {
    status,
    account,
    creditsUsed: used,
    entitlement,
    percentUsed,
    resetAt: reset.toISOString(),
    forecastAt,
    asOf: sample.toISOString(),
    overagePermitted: q.overage_permitted === true,
  };
}

export async function loadCopilotQuota(
  run: GhRunner = runGh,
  timeoutMs = GH_TIMEOUT_MS + 500,
): Promise<CopilotQuota> {
  let timer: NodeJS.Timeout | undefined;
  try {
    const result = Promise.all([run('user', '.login'), run('copilot_internal/user')]);
    const [account, quotaJson] = await Promise.race([
      result,
      new Promise<never>((_, reject) => {
        timer = setTimeout(() => reject(new Error('GitHub Copilot quota check timed out')), timeoutMs);
      }),
    ]);
    return projectCopilotQuota(JSON.parse(quotaJson), account);
  } catch (error) {
    return {
      status: 'unavailable',
      detail: (error as Error).message || 'GitHub Copilot quota unavailable',
    };
  } finally {
    if (timer) clearTimeout(timer);
  }
}

let cached: { value: CopilotQuota; expiresAt: number } | null = null;
let inFlight: Promise<CopilotQuota> | null = null;

/** Short process-local cache and in-flight de-duplication avoid repeated gh/API work. */
export async function getCopilotQuota(): Promise<CopilotQuota> {
  if (cached && cached.expiresAt > Date.now()) return cached.value;
  if (inFlight) return inFlight;
  inFlight = loadCopilotQuota().then((value) => {
    cached = {
      value,
      expiresAt: Date.now() + (value.status === 'unavailable' ? ERROR_CACHE_MS : CACHE_MS),
    };
    return value;
  }).finally(() => { inFlight = null; });
  return inFlight;
}
