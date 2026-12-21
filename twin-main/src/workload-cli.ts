// Copyright (c) Microsoft Corporation.
// Licensed under the MIT License.

// CLI-side helpers for the one-shot `twin stop|restart --if-idle` gate.

export type { WorkloadResult } from './web/workload.js';

export type GateOutcome = 'proceed' | 'proceed-degraded' | 'skip';

export interface GateDecision {
  outcome: GateOutcome;
  reason: string;
}

/**
 * Decide what a busy-gated stop/restart should do for ONE target. Pure.
 *
 * `--if-idle` blocks only genuine main conversation turns currently in flight.
 * Queued events, sub-agents, schedules, and quiet-time thresholds are ignored.
 */
export function decideGate(input: {
  ifIdle: boolean;
  probe: unknown;
  /** True only after an explicit HTTP 404 from the workload endpoint. */
  degraded: boolean;
}): GateDecision {
  if (!input.ifIdle) return { outcome: 'proceed', reason: 'no idle gate' };
  if (input.degraded) {
    return { outcome: 'proceed-degraded', reason: 'workload probe unavailable' };
  }
  const counts = input.probe && typeof input.probe === 'object' && 'counts' in input.probe
    ? input.probe.counts : null;
  const count = counts && typeof counts === 'object' && 'mainTurnsInFlight' in counts
    ? counts.mainTurnsInFlight : null;
  if (typeof count !== 'number' || !Number.isSafeInteger(count) || count < 0) {
    throw new Error('/api/twin/workload returned an invalid main-turn count; refusing to stop or restart');
  }
  if (count > 0) {
    return {
      outcome: 'skip',
      reason: `${count} main conversation turn${count === 1 ? '' : 's'} in flight`,
    };
  }
  return { outcome: 'proceed', reason: 'no main conversation turns in flight' };
}

export type TargetResult = 'acted' | 'skipped' | 'error';

/** Aggregate per-target results into a process exit code.
 *   0 = all acted, 3 = one or more skipped (busy) and none errored,
 *   1 = one or more errored (error takes precedence over skip). */
export function aggregateExit(results: TargetResult[]): 0 | 1 | 3 {
  if (results.includes('error')) return 1;
  if (results.includes('skipped')) return 3;
  return 0;
}

// ---- injectable HTTP probe -----------------------------------------------

type FetchFn = typeof fetch;

export interface WorkloadFetch {
  /** Untrusted JSON body, or null when the endpoint 404s / is unreachable / errors. */
  probe: unknown;
  /** HTTP status (404 = capability absent on the running bundle; 0 = could not
   *  connect / non-JSON). */
  status: number;
}

/** GET /api/twin/workload once. Never throws; the caller decides that only
 *  status 404 may degrade while every other failure must fail closed. */
export async function fetchWorkload(
  baseUrl: string,
  fetchFn: FetchFn = fetch,
): Promise<WorkloadFetch> {
  try {
    const res = await fetchFn(`${baseUrl}/api/twin/workload`, { signal: AbortSignal.timeout(5000) });
    if (res.status === 404) return { probe: null, status: 404 };
    if (!res.ok) return { probe: null, status: res.status };
    const probe: unknown = await res.json();
    return { probe, status: res.status };
  } catch {
    return { probe: null, status: 0 };
  }
}
