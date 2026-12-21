// Copyright (c) Microsoft Corporation.
// Licensed under the MIT License.

import { randomUUID } from 'node:crypto';
import { ManagedIdentityCredential } from '@azure/identity';
import { log } from '../shared/log.js';
import { sanitizeErrorMessage } from '../shared/safe-error.js';
import type { IdentityProvider } from './store.js';

const callerIdentity = new ManagedIdentityCredential();
export interface ProviderToken { accessToken: string; expiresOnTimestamp: number }
export class ProviderRequestError extends Error {
  constructor(readonly status: number, readonly code: string, readonly requestId: string, readonly retryAfterMs: number) {
    super(`Identity provider returned HTTP ${status} (${code}); requestId=${requestId}`);
  }
}

export async function providerRequest(provider: IdentityProvider, operation: 'status' | 'token' | 'activity', botAppId?: string): Promise<unknown> {
  const requestId = randomUUID();
  const started = Date.now();
  let stage = 'caller_auth';
  log.info('[identity-provider] request start', { requestId, providerId: provider.id, botAppId, operation, url: provider.url });
  try {
    const callerToken = await callerIdentity.getToken(`api://${provider.audience}/.default`, { abortSignal: AbortSignal.timeout(15000) });
    stage = 'provider_http';
    const response = await fetch(`${provider.url}/v1/${operation}`, {
      method: 'POST', redirect: 'error',
      headers: { Authorization: `Bearer ${callerToken.token}`, 'Content-Type': 'application/json', 'x-request-id': requestId },
      body: JSON.stringify({ providerId: provider.id, ...(botAppId ? { botAppId, purpose: operation === 'activity' ? 'activity' : 'connector' } : {}) }),
      signal: AbortSignal.timeout(30000),
    });
    log.info('[identity-provider] response', { requestId, providerId: provider.id, botAppId, operation, status: response.status, durationMs: Date.now() - started });
    if (!response.ok) {
      const body: unknown = await response.json();
      const code = body && typeof body === 'object' && 'error' in body && body.error === 'IDENTITY_NOT_READY'
        ? 'IDENTITY_NOT_READY' : 'PROVIDER_ERROR';
      const retry = response.headers.get('retry-after');
      const delay = retry && /^\d+$/.test(retry) ? Number(retry) * 1000 : 5000;
      throw new ProviderRequestError(response.status, code, requestId, delay);
    }
    stage = 'response_validation';
    const result: unknown = await response.json();
    if (!result || typeof result !== 'object' || !('providerId' in result) || result.providerId !== provider.id ||
        (botAppId && (!('botAppId' in result) || result.botAppId !== botAppId))) {
      throw new Error('Identity provider response identity mismatch');
    }
    log.info('[identity-provider] request complete', { requestId, providerId: provider.id, botAppId, operation, source: 'remote', durationMs: Date.now() - started });
    return result;
  } catch (error) {
    log.error('[identity-provider] request failed', {
      requestId, providerId: provider.id, botAppId, operation, stage, durationMs: Date.now() - started,
      error: sanitizeErrorMessage(error),
      stack: error instanceof Error ? error.stack?.split('\n').slice(1).join('\n') : undefined,
    });
    throw error;
  }
}

export async function providerToken(provider: IdentityProvider, botAppId: string): Promise<ProviderToken> {
  const result = await providerRequest(provider, 'token', botAppId);
  if (!result || typeof result !== 'object' || !('accessToken' in result) || typeof result.accessToken !== 'string' || !result.accessToken ||
      !('expiresOnTimestamp' in result) || typeof result.expiresOnTimestamp !== 'number' ||
      !Number.isFinite(result.expiresOnTimestamp) || result.expiresOnTimestamp <= Date.now() + 120_000) {
    throw new Error('Identity provider returned an invalid or near-expiry token');
  }
  return { accessToken: result.accessToken, expiresOnTimestamp: result.expiresOnTimestamp };
}
