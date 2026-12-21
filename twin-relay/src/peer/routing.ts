// Copyright (c) Microsoft Corporation.
// Licensed under the MIT License.

import type { TokenCredential } from '@azure/core-auth';

import { A2APeerCentralClient } from './client.js';
import {
  type PeerRoutingConfig,
  type PeerRoutingStore,
  type PeerServiceEntry,
  type PeerServiceKey,
} from './routing-store.js';
import type { PeerCentralClient } from './types.js';
import { peerScopeId } from './addressing.js';
import { peerReadScope } from './read-scope.js';

export class PeerRouteNotConfiguredError extends Error {
  constructor(message: string) {
    super(message);
    this.name = 'PeerRouteNotConfiguredError';
  }
}

export interface ResolvedPeerService {
  key: PeerServiceKey;
  config: PeerServiceEntry;
  central: PeerCentralClient;
}

export class PeerCentralRouter {
  private readonly clients = new Map<string, PeerCentralClient>();

  constructor(
    private readonly store: Pick<PeerRoutingStore, 'read'>,
    private readonly credential: TokenCredential,
    private readonly audience: string,
  ) {}

  async config(): Promise<PeerRoutingConfig> {
    return this.store.read();
  }

  async forScope(scopeId: string): Promise<ResolvedPeerService> {
    const config = await this.store.read();
    const key = config.conversationRoutes[peerScopeId(scopeId)]
      ?? (config.services.prod ? 'prod' : undefined);
    if (!key) {
      throw new PeerRouteNotConfiguredError(
        `Peer service is not configured for exact conversation ${scopeId}.`,
      );
    }
    return this.resolve(config, key);
  }

  async forManagement(key?: PeerServiceKey): Promise<ResolvedPeerService> {
    const scope = peerReadScope.getStore();
    let pending = scope?.active ? scope.routing.get(this.store) : undefined;
    if (!pending) {
      pending = this.store.read();
      if (scope?.active) {
        const read = pending;
        pending = read.catch(error => {
          if (scope.routing.get(this.store) === pending) scope.routing.delete(this.store);
          throw error;
        });
        scope.routing.set(this.store, pending);
      }
    }
    const config = await pending;
    const selected = key ?? config.managementServiceKey;
    if (!selected) {
      throw new PeerRouteNotConfiguredError('Peer management service is not configured.');
    }
    return this.resolve(config, selected);
  }

  async isAllowedCaller(oid: string): Promise<boolean> {
    const config = await this.store.read();
    return Object.values(config.services).some(
      (entry) => entry?.callerOid === oid.toLowerCase(),
    );
  }

  async assertScopeCaller(scopeId: string, oid: string): Promise<ResolvedPeerService> {
    const resolved = await this.forScope(scopeId);
    if (resolved.config.callerOid !== oid.toLowerCase()) {
      throw new PeerRouteNotConfiguredError(
        `Peer caller is not configured for exact conversation ${scopeId}.`,
      );
    }
    return resolved;
  }

  private resolve(config: PeerRoutingConfig, key: PeerServiceKey): ResolvedPeerService {
    const entry = config.services[key];
    if (!entry) {
      throw new PeerRouteNotConfiguredError(`Peer service ${key} is not configured.`);
    }
    const cacheKey = `${entry.url}\0${this.audience}`;
    let central = this.clients.get(cacheKey);
    if (!central) {
      central = new A2APeerCentralClient(entry.url, this.credential, this.audience);
      this.clients.set(cacheKey, central);
    }
    return { key, config: entry, central };
  }
}
