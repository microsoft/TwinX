// Copyright (c) Microsoft Corporation.
// Licensed under the MIT License.

import type { AppConfig } from '../config.js';
import { log } from '../shared/log.js';
import { openPeerInboxStore } from './inbox-store.js';
import { openPeerTaskStore } from './task-store.js';
import { openPeerRoutingStore } from './routing-store.js';

export async function openOptionalPeerStores(cfg: Pick<AppConfig, 'settingsPath'>) {
  try {
    const inbox = await openPeerInboxStore();
    const tasks = await openPeerTaskStore();
    const routing = await openPeerRoutingStore(cfg);
    const routingConfig = await routing.read();
    return { inbox, tasks, routing, routingConfig };
  } catch (error) {
    log.error('[peer] storage initialization failed; continuing without Peer', {
      event: 'peer.initialization.failed',
      err: error instanceof Error ? error.stack : String(error),
    });
    return undefined;
  }
}
