// Copyright (c) Microsoft Corporation.
// Licensed under the MIT License.

import { randomUUID } from 'node:crypto';
import { getAdapter, isAxiosError, type AxiosAdapter, type AxiosInstance, type InternalAxiosRequestConfig } from 'axios';
import { log } from '../shared/log.js';

const ENDPOINTS = [
  ['pilot1.botapi.skype.com', 'amer'],
  ['smba.trafficmanager.net', 'apac'],
  ['smba.trafficmanager.net', 'amer'],
] as const;
const FALLBACK_BUDGET_MS = 15_000;
const CACHE_TTL_MS = 5 * 60_000;
const installed = new WeakSet<object>();
const successfulRoutes = new Map<string, { url: string; expiresAt: number }>();

interface Context {
  botAppId: string;
  tenantId: string;
  conversationId?: string;
}

export function connectorFallbackUrls(original: string, tenantId: string): string[] {
  let url: URL;
  try { url = new URL(original); } catch { return []; }
  const match = /^\/(amer|apac|emea)\/([0-9a-f-]{36})(\/v3\/conversations\/.+)$/i.exec(url.pathname);
  if (url.protocol !== 'https:' || url.port || url.username || url.password || url.hash
    || !match || match[2].toLowerCase() !== tenantId.toLowerCase()
    || !(url.hostname === 'smba.trafficmanager.net'
      || (url.hostname === 'pilot1.botapi.skype.com' && match[1].toLowerCase() === 'amer'))) return [];
  return ENDPOINTS.filter(([host, region]) => host !== url.hostname || region !== match[1].toLowerCase()).map(([host, region]) => {
    const candidate = new URL(url);
    candidate.hostname = host;
    candidate.pathname = `/${region}/${match[2]}${match[3]}`;
    return candidate.href;
  });
}

async function send(adapter: AxiosAdapter, config: InternalAxiosRequestConfig) {
  try {
    return { response: await adapter(config), error: undefined };
  } catch (error) {
    if (!isAxiosError(error) || error.response?.status !== 401) throw error;
    return { response: error.response, error };
  }
}

export function installConnectorFallback(
  client: Pick<AxiosInstance, 'defaults' | 'getUri'>,
  context: Context,
  readEnabled: () => Promise<boolean>,
): void {
  if (installed.has(client)) return;
  installed.add(client);
  const transport = getAdapter(client.defaults.adapter);
  // Intercept before the SDK's response interceptor discards the HTTP status.
  client.defaults.adapter = async (config) => {
    const originalUrl = client.getUri(config);
    const key = JSON.stringify([context.botAppId, context.tenantId, originalUrl]);
    const fields = { ...context, requestId: randomUUID(), method: config.method };
    const replayable = config.data === undefined || typeof config.data === 'string' || Buffer.isBuffer(config.data);
    const enabled = async () => {
      try { return await readEnabled(); }
      catch (error) {
        log.warn('[connector-fallback] setting unavailable', {
          ...context, error: error instanceof Error ? error.message : String(error),
        });
        return false;
      }
    };
    const cached = successfulRoutes.get(key);
    if (cached && cached.expiresAt <= Date.now()) {
      successfulRoutes.delete(key);
      log.info('[connector-fallback] cache-expired', { ...fields, originalUrl });
    } else if (cached && replayable && await enabled() && cached.expiresAt > Date.now()) {
      const started = Date.now();
      log.info('[connector-fallback] cache-hit', { ...fields, originalUrl, url: cached.url });
      let cachedOutcome;
      try {
        cachedOutcome = await send(transport, { ...config, baseURL: undefined, url: cached.url, maxRedirects: 0 });
      } catch (error) {
        log.warn('[connector-fallback] cache-failed', {
          ...fields, url: cached.url, elapsedMs: Date.now() - started,
          status: isAxiosError(error) ? error.response?.status : undefined,
          errorCode: isAxiosError(error) ? error.code : 'TRANSPORT_ERROR',
        });
        throw error;
      }
      log.info('[connector-fallback] cache-result', {
        ...fields, url: cached.url, status: cachedOutcome.response.status, elapsedMs: Date.now() - started,
      });
      if (cachedOutcome.response.status !== 401) return cachedOutcome.response;
      // An older in-flight 401 must not evict a route another request just learned.
      if (successfulRoutes.get(key) === cached) successfulRoutes.delete(key);
      log.warn('[connector-fallback] cache-invalidated', { ...fields, originalUrl, url: cached.url, status: 401 });
    }
    let outcome = await send(transport, config);
    if (outcome.response.status !== 401) return outcome.response;
    if (!await enabled()) {
      if (outcome.error) throw outcome.error;
      return outcome.response;
    }
    const candidates = connectorFallbackUrls(originalUrl, context.tenantId);
    if (!candidates.length || !replayable) {
      log.warn('[connector-fallback] skipped', {
        ...fields, reason: !candidates.length ? 'unsupported-url' : 'non-replayable-body',
      });
    } else {
      const deadline = Date.now() + FALLBACK_BUDGET_MS;
      log.warn('[connector-fallback] started', {
        ...fields, originalUrl, candidateCount: candidates.length, originalStatus: 401,
      });
      for (const [index, url] of candidates.entries()) {
        if (index > 0 && !await enabled()) {
          log.warn('[connector-fallback] stopped', { ...fields, reason: 'disabled-or-unavailable' });
          break;
        }
        const remaining = deadline - Date.now();
        if (remaining <= 0 || config.signal?.aborted) {
          log.warn('[connector-fallback] stopped', {
            ...fields, reason: config.signal?.aborted ? 'aborted' : 'deadline',
          });
          break;
        }
        const started = Date.now();
        try {
          outcome = await send(transport, {
            ...config, baseURL: undefined, url, maxRedirects: 0,
            timeout: Math.min(config.timeout || FALLBACK_BUDGET_MS, remaining),
          });
        } catch (error) {
          log.warn('[connector-fallback] failed', {
            ...fields, attempt: index + 1, url, elapsedMs: Date.now() - started,
            status: isAxiosError(error) ? error.response?.status : undefined,
            errorCode: isAxiosError(error) ? error.code : 'TRANSPORT_ERROR',
          });
          throw error;
        }
        const status = outcome.response.status;
        let responseData: unknown = outcome.response.data;
        if (status >= 200 && status < 300 && typeof responseData === 'string' && responseData.trim()) {
          try { responseData = JSON.parse(responseData); }
          catch {
            log.warn('[connector-fallback] non-JSON response', { ...fields, attempt: index + 1, status });
          }
        }
        log.info('[connector-fallback] result', {
          ...fields, attempt: index + 1, url, status, elapsedMs: Date.now() - started,
          responseRequestId: outcome.response.headers['x-ms-request-id'] ?? outcome.response.headers['request-id']
            ?? outcome.response.headers['x-ms-activity-id'],
          messageId: responseData && typeof responseData === 'object' && 'id' in responseData
            && typeof responseData.id === 'string' ? responseData.id : undefined,
        });
        if (status >= 200 && status < 300) {
          const now = Date.now();
          for (const [expiredKey, entry] of successfulRoutes) {
            if (entry.expiresAt <= now) successfulRoutes.delete(expiredKey);
          }
          successfulRoutes.set(key, { url, expiresAt: now + CACHE_TTL_MS });
          log.info('[connector-fallback] cache-stored', { ...fields, originalUrl, url, expiresAt: now + CACHE_TTL_MS });
        }
        if (status !== 401) return outcome.response;
      }
      if (outcome.response.status === 401) {
        log.warn('[connector-fallback] exhausted', { ...fields, status: 401 });
      }
    }
    if (outcome.error) throw outcome.error;
    return outcome.response;
  };
}
