// Copyright (c) Microsoft Corporation.
// Licensed under the MIT License.

import {
  DefaultAzureCredential,
  ManagedIdentityCredential,
} from '@azure/identity';
import type { TokenCredential } from '@azure/core-auth';
import { loadConfig } from './config.js';
import { A2ARelayDeliveryClient } from './delivery.js';
import { errorFields, peerLog } from './log.js';
import { AzureTablePeerStore, boundedTokenCredential } from './table-store.js';
import { createPeerRuntime } from './runtime.js';

function credential(managedIdentityClientId?: string): TokenCredential {
  const inner = managedIdentityClientId
    ? new ManagedIdentityCredential(managedIdentityClientId)
    : new DefaultAzureCredential();
  return boundedTokenCredential(inner, 15_000);
}

export async function main(): Promise<void> {
  const config = loadConfig();
  const azureCredential = credential(config.managedIdentityClientId);
  const store = new AzureTablePeerStore(
    config.tablesEndpoint,
    config.tablePrefix,
    azureCredential,
  );
  const delivery = new A2ARelayDeliveryClient(
    azureCredential,
    config.relayAudience,
    config.sendOwnerOid,
  );
  const runtime = await createPeerRuntime(config, store, delivery);
  const server = runtime.app.listen(config.port, () => {
    peerLog.info('peer', 'service.listening', {
      port: config.port,
      sendOwnerOid: config.sendOwnerOid,
      authValidator: 'jose',
    });
    runtime.start();
  });

  const shutdown = (): void => {
    runtime.pause();
    server.close(() => {
      void runtime.stop().then(() => process.exit(0)).catch(error => {
        peerLog.error('peer', 'service.shutdown.failed', errorFields(error));
        process.exit(1);
      });
    });
  };
  process.once('SIGINT', shutdown);
  process.once('SIGTERM', shutdown);
}

void main().catch((error: unknown) => {
  peerLog.error('peer', 'service.fatal', errorFields(error));
  process.exitCode = 1;
});
