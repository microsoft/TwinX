// Copyright (c) Microsoft Corporation.
// Licensed under the MIT License.

import { MsalTokenProvider, type AuthConfiguration, type CloudAdapter } from '@microsoft/agents-hosting';
import { providerToken, type ProviderToken } from '../identity/client.js';
import type { IdentityProvider } from '../identity/store.js';
import { log } from '../shared/log.js';

export type IdentityResolver = (botAppId: string) => Promise<IdentityProvider | null>;

export function configureIdentityProvider(adapter: CloudAdapter, cfg: AuthConfiguration, resolve?: IdentityResolver): void {
  if (!resolve) return;
  const provider = new RoutedTokenProvider(cfg, resolve);
  const original = adapter.connectionManager;
  const select = (local: ReturnType<typeof original.getDefaultConnection>) =>
    local.connectionSettings?.clientId === cfg.clientId ? provider : local;
  adapter.connectionManager = {
    getConnection: name => select(original.getConnection(name)),
    getDefaultConnection: () => select(original.getDefaultConnection()),
    getTokenProvider: (identity, serviceUrl) => select(original.getTokenProvider(identity, serviceUrl)),
    getTokenProviderFromActivity: (identity, activity) => select(original.getTokenProviderFromActivity(identity, activity)),
    getDefaultConnectionConfiguration: () => original.getDefaultConnectionConfiguration(),
  };
}

/** Resolve before checking token cache, so changes apply to existing adapters. */
export class RoutedTokenProvider extends MsalTokenProvider {
  private cached?: ProviderToken & { key: string };
  private readonly pending = new Map<string, Promise<ProviderToken>>();
  constructor(cfg: AuthConfiguration, private readonly resolve: IdentityResolver) { super(cfg); }

  override async getAccessToken(cfgOrScope: AuthConfiguration | string, requestedScope?: string): Promise<string> {
    const cfg = typeof cfgOrScope === 'string' ? this.connectionSettings : cfgOrScope;
    const requested = typeof cfgOrScope === 'string' ? cfgOrScope : requestedScope;
    if (!cfg?.clientId || cfg.clientId !== this.connectionSettings?.clientId || !requested) throw new Error('Token request does not match adapter bot');
    const provider = await this.resolve(cfg.clientId);
    if (!provider) {
      log.debug('[identity-provider] local token', { botAppId: cfg.clientId });
      return super.getAccessToken(cfg, requested);
    }
    const scope = requested === 'https://api.botframework.com' ? `${requested}/.default` : requested;
    if (scope !== 'https://api.botframework.com/.default') {
      log.warn('[identity-provider] unsupported scope', { botAppId: cfg.clientId, providerId: provider.id });
      throw new Error('Remote identity provider only supports Connector tokens');
    }
    const key = `${provider.id}|${provider.url}|${provider.audience}`;
    if (this.cached?.key === key && this.cached.expiresOnTimestamp > Date.now() + 120_000) {
      log.info('[identity-provider] cache hit', { botAppId: cfg.clientId, providerId: provider.id });
      return this.cached.accessToken;
    }
    let request = this.pending.get(key);
    if (!request) {
      request = providerToken(provider, cfg.clientId);
      this.pending.set(key, request);
    }
    try {
      const token = await request;
      this.cached = { ...token, key };
      return token.accessToken;
    } finally {
      if (this.pending.get(key) === request) this.pending.delete(key);
    }
  }
}
