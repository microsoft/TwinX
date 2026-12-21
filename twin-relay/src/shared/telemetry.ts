// Copyright (c) Microsoft Corporation.
// Licensed under the MIT License.

// Application Insights wiring + a single structured usage event (issue #111).
//
// Two layers:
//   1. Auto-collection — once initTelemetry() runs with a connection string, the
//      classic App Insights SDK ships every console line (our log.*) as a trace,
//      plus HTTP requests / exceptions / dependencies. Zero call-site changes.
//   2. `relay_usage` custom events — typed, queryable usage dimensions emitted at
//      the inbound / outbound / ws choke points. These carry ONLY non-PII fields
//      (full bot id, full conv/channel/thread id, truncated msg id, convType,
//      activity type, direction, duration, sizes) — NEVER owner/user identity,
//      conversation title, or message content.
//
// Everything here is best-effort and must never throw into the relay hot path.

import appInsights from 'applicationinsights';
import { log } from './log.js';
import { getInstanceId } from './instance-config.js';

type UsageProps = Record<string, string | undefined>;
type UsageMeasurements = Record<string, number | undefined>;

let client: (typeof appInsights.defaultClient) | undefined;
let enabled = false;

/** Strip query strings and fragments before request/dependency URLs leave the relay. */
export function stripTelemetryQuery(value: string): string {
  const cut = value.search(/[?#]/);
  return cut === -1 ? value : value.slice(0, cut);
}

/** True once App Insights is configured and started. */
export function telemetryEnabled(): boolean {
  return enabled;
}

/**
 * Initialize App Insights from APPLICATIONINSIGHTS_CONNECTION_STRING. No-op (and
 * a single info line) when the env var is absent, so local dev never needs it.
 * Call ONCE, as early as possible in boot — before the HTTP server is created —
 * so request auto-collection is in place.
 */
export function initTelemetry(): void {
  const conn = process.env.APPLICATIONINSIGHTS_CONNECTION_STRING;
  if (!conn || conn.length === 0) {
    log.info('[telemetry] App Insights disabled (no APPLICATIONINSIGHTS_CONNECTION_STRING)');
    return;
  }
  try {
    appInsights
      .setup(conn)
      .setAutoCollectConsole(true, true) // console.log/warn/error -> traces
      .setAutoCollectRequests(true)
      .setAutoCollectExceptions(true)
      .setAutoCollectDependencies(true)
      .setAutoCollectPerformance(true, true)
      .setSendLiveMetrics(false)
      .setInternalLogging(false, false);
    client = appInsights.defaultClient;
    const configuredEnvironment = process.env.TWIN_ENVIRONMENT?.trim().toLowerCase();
    const environment = configuredEnvironment === 'prod' || configuredEnvironment === 'test'
      ? configuredEnvironment : process.env.WEBSITE_SITE_NAME ? 'unknown' : 'local';
    const instanceId = getInstanceId();
    const siteName = process.env.WEBSITE_SITE_NAME || 'local';
    const role = `twin-relay-${environment}-${instanceId}`;
    client.commonProperties = { ...client.commonProperties, environment, instanceId, siteName };
    const tags = client.context.tags;
    tags[client.context.keys.cloudRole] = role;
    tags[client.context.keys.cloudRoleInstance] =
      process.env.WEBSITE_INSTANCE_ID || process.env.COMPUTERNAME || 'local';
    // Auto collectors and custom events share this processor; callers cannot
    // override the site's identity through per-item properties, and query
    // strings (OAuth codes, user search filters) never leave in telemetry URLs.
    client.addTelemetryProcessor(envelope => {
      const baseData = envelope.data?.baseData as Record<string, unknown> | undefined;
      if (baseData) {
        Object.assign((baseData.properties ??= {}) as Record<string, unknown>, { environment, instanceId, siteName });
        if (typeof baseData.url === 'string') baseData.url = stripTelemetryQuery(baseData.url);
        if (typeof baseData.data === 'string' && /^(?:https?:\/\/|\/)/i.test(baseData.data)) {
          baseData.data = stripTelemetryQuery(baseData.data);
        }
      }
      return true;
    });
    appInsights.start();
    enabled = true;
    log.info('[telemetry] App Insights enabled', { role, environment, instanceId, siteName });
  } catch (err) {
    log.warn('[telemetry] App Insights init failed', { err: (err as Error).message });
  }
}

/**
 * Emit a structured usage event. Non-PII by contract — callers pass only ids,
 * types, direction, and durations/sizes. Undefined / empty props are dropped so
 * customDimensions stay clean. Best-effort; never throws.
 */
export function trackUsage(name: string, props: UsageProps, measurements?: UsageMeasurements): void {
  if (!enabled || !client) return;
  try {
    const properties: Record<string, string> = {};
    for (const [k, v] of Object.entries(props)) {
      if (typeof v === 'string' && v.length > 0) properties[k] = v;
    }
    let m: Record<string, number> | undefined;
    if (measurements) {
      m = {};
      for (const [k, v] of Object.entries(measurements)) {
        if (typeof v === 'number' && Number.isFinite(v)) m[k] = v;
      }
    }
    client.trackEvent({ name, properties, measurements: m });
  } catch {
    // best-effort — telemetry must never break the relay
  }
}

/** Flush buffered telemetry (call on graceful shutdown). Best-effort. */
export function flushTelemetry(): void {
  try {
    client?.flush();
  } catch {
    // ignore
  }
}
