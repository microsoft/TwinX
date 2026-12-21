// Copyright (c) Microsoft Corporation.
// Licensed under the MIT License.

import { AsyncLocalStorage } from 'node:async_hooks';
import type { PeerCentralClient } from './types.js';
import type { PeerRoutingConfig, PeerRoutingStore } from './routing-store.js';

export interface PeerReadScope {
  active: boolean;
  routing: Map<Pick<PeerRoutingStore, 'read'>, Promise<PeerRoutingConfig>>;
  metadata: Map<PeerCentralClient, Map<string, {
    signature: string;
    promise: Promise<void>;
  }>>;
}

export const peerReadScope = new AsyncLocalStorage<PeerReadScope>();
