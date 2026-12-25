// Copyright (c) Microsoft Corporation.
// Licensed under the MIT License.

import { createAgentCard } from './a2a-handler.js';
import { createApp } from './app.js';
import { EntraBearerAuthenticator } from './auth.js';
import type { PeerConfig } from './config.js';
import { errorFields, peerLog } from './log.js';
import { PeerService } from './peer-service.js';
import { RetryWorker } from './retry-worker.js';
import { TaskWorker } from './task-worker.js';
import type { PeerStore, RelayDeliveryClient, RelayDirectoryClient } from './types.js';

export type PeerRuntimeConfig = Omit<PeerConfig,
  'port' | 'tablesEndpoint' | 'tablePrefix' | 'managedIdentityClientId' | 'relayAudience' | 'sendOwnerOid'>;

/** Storage and outbound credentials are host boundaries; HTTP, service and workers are shared. */
export async function createPeerRuntime(
  config: PeerRuntimeConfig, store: PeerStore, delivery: RelayDeliveryClient & RelayDirectoryClient,
  options: { allowInsecureRelayUrls?: boolean } = {},
) {
  await store.initialize();
  let nudgeTaskWorker: (() => void) | undefined;
  const service = new PeerService(store, {
    messageTtlMs: config.messageTtlMs, maxMessageChars: config.maxMessageChars,
    allowedRelayOrigins: config.allowedRelayOrigins, relayOriginsByOid: config.relayOriginsByOid,
    legacyRelayOids: config.legacyRelayOids, allowInsecureRelayUrls: options.allowInsecureRelayUrls,
    onTaskAccepted: () => nudgeTaskWorker?.(),
  }, delivery);
  const authenticator = new EntraBearerAuthenticator({
    tenantId: config.tenantId, audience: config.audience, allowedOids: config.allowedRelayOids,
    ...(config.jwksUri ? { jwksUri: config.jwksUri } : {}),
  });
  const workerOptions = {
    maxAttempts: config.maxAttempts, baseRetryMs: config.baseRetryMs, maxRetryMs: config.maxRetryMs,
    batchSize: config.workerBatchSize, leaseMs: config.deliveryLeaseMs, intervalMs: config.workerIntervalMs,
  };
  const worker = new RetryWorker(store, delivery, workerOptions);
  const taskWorker = new TaskWorker(store, delivery, { ...workerOptions, pollMs: Math.max(config.workerIntervalMs, 2_000) });
  nudgeTaskWorker = () => taskWorker.nudge();
  const app = createApp({
    authenticator,
    service,
    agentCard: createAgentCard(config.publicUrl, config.tenantId),
    getWorkersHealth: () => ({ retry: worker.getHealth(), task: taskWorker.getHealth() }),
  });
  let membershipRefresh: NodeJS.Timeout | undefined;
  let membershipWork: Promise<void> | undefined;
  const pause = () => {
    clearInterval(membershipRefresh); membershipRefresh = undefined;
    worker.stop(); taskWorker.stop();
  };
  return {
    app, service,
    start() {
      if (membershipRefresh) return;
      membershipRefresh = setInterval(() => {
        if (!membershipWork) membershipWork = service.refreshMemberships()
          .then(() => undefined)
          .catch(error => peerLog.warn('peer-membership', 'refresh.failed', errorFields(error)))
          .finally(() => { membershipWork = undefined; });
      }, 600_000);
      membershipRefresh.unref();
      worker.start(); taskWorker.start();
    },
    pause,
    async stop() {
      pause();
      await Promise.all([worker.drain(), taskWorker.drain(), membershipWork]);
    },
  };
}
