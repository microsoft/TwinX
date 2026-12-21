// Copyright (c) Microsoft Corporation.
// Licensed under the MIT License.

import { AsyncLocalStorage } from 'node:async_hooks';
import { randomUUID } from 'node:crypto';
import type { TableServiceClientOptions } from '@azure/data-tables';
import { log } from './log.js';

export const networkDiagnostics = new AsyncLocalStorage<{
  requestId: string;
  phase: string;
  finished: boolean;
}>();

export async function traceNetworkOperation<T>(
  kind: 'table_http' | 'peer_http' | 'peer_token',
  operation: string,
  action: () => Promise<T>,
  fields: Record<string, unknown> = {},
): Promise<T> {
  const context = networkDiagnostics.getStore();
  if (!context || context.finished) return action();
  const { requestId, phase } = context;
  const verbose = process.env.TWIN_LOG_DEBUG === '1';
  const started = performance.now();
  let outcome = 'completed';
  try {
    return await action();
  } catch (error) {
    outcome = 'failed';
    fields.errorClass = error instanceof Error ? error.name : 'UnknownError';
    if (error && typeof error === 'object' && 'statusCode' in error && typeof error.statusCode === 'number') {
      fields.statusCode = error.statusCode;
    }
    throw error;
  } finally {
    const status = fields.statusCode;
    // Missing cards and point lookups are expected negative results.
    const failed = status !== 404 && (outcome === 'failed' || (typeof status === 'number' && status >= 400));
    if (verbose || failed) {
      const write = failed ? log.warn : log.debug;
      write('[portal] network operation completed', {
        event: 'portal.network.operation.completed', requestId, operationId: randomUUID(), phase,
        kind, operation, outcome: failed ? 'failed' : outcome,
        durationMs: Math.round(performance.now() - started), ...fields,
      });
    }
  }
}

export const networkTableOptions: TableServiceClientOptions = {
  additionalPolicies: [{
    position: 'perCall',
    policy: {
      name: 'network-diagnostics',
      async sendRequest(request, next) {
        const context = networkDiagnostics.getStore();
        if (!context || context.finished) return next(request);
        const url = new URL(request.url);
        const fields: Record<string, unknown> = {
          method: request.method, table: url.pathname.split('/')[1].split('(')[0],
          targetOrigin: url.origin,
        };
        return traceNetworkOperation('table_http', url.pathname.includes('(') ? 'entity' : 'collection', async () => {
          const response = await next(request);
          fields.statusCode = response.status;
          return response;
        }, fields);
      },
    },
  }],
};
