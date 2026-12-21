// Copyright (c) Microsoft Corporation.
// Licensed under the MIT License.

import { mkdir } from 'node:fs/promises';
import { join } from 'node:path';
import { decodeJwt } from 'jose';
import { log } from '../log.js';
import {
  formatAuthFailure,
  InteractiveSignInRequired,
  type AuthPath,
  type TokenSet,
  type TokenSource,
} from './az-cli-source.js';

const OIDC_SCOPES = ['openid', 'profile', 'offline_access'];
const INTERACTION_REQUIRED_CODES = new Set([
  'interaction_required',
  'consent_required',
  'login_required',
  'invalid_grant',
  'no_tokens_found',
  'refresh_token_expired',
  'native_account_unavailable',
  'ui_not_allowed',
  'bad_token',
  'no_account_found',
]);

export interface BrokerConfig {
  relayUrl: string;
  botAppId: string;
  tenantId: string;
  /** API app registration used as the native client, not the individual Teams bot. */
  clientId: string;
  expectedOid: string;
  expectedUpn?: string;
  /** Bot data directory used to store the OS-encrypted persistent MSAL token cache. */
  cacheDir?: string;
}

export interface BrokerCredential {
  getTokens(
    interactive: boolean,
    options?: { forceRefresh?: boolean },
  ): Promise<{ idToken: string; accessToken: string }>;
}

export interface BrokerCredentialDeps {
  platform?: NodeJS.Platform;
  openUrl?: (url: string) => Promise<void>;
  loadMsal?: () => Promise<{
    PublicClientApplication: typeof import('@azure/msal-node').PublicClientApplication;
    NativeBrokerPlugin?: typeof import('@azure/msal-node-extensions').NativeBrokerPlugin;
    PersistenceCreator?: typeof import('@azure/msal-node-extensions').PersistenceCreator;
    PersistenceCachePlugin?: typeof import('@azure/msal-node-extensions').PersistenceCachePlugin;
    DataProtectionScope?: typeof import('@azure/msal-node-extensions').DataProtectionScope;
  }>;
}

class RejectedWamLogin extends Error {
  constructor(readonly action: 'login' | 'renew', message: string) {
    super(message);
  }
}

async function defaultOpenUrl(url: string): Promise<void> {
  const { default: open } = await import('open');
  await open(url);
}

async function defaultLoadMsal() {
  const msalNode = await import('@azure/msal-node');
  try {
    const msalExt = await import('@azure/msal-node-extensions');
    return {
      PublicClientApplication: msalNode.PublicClientApplication,
      NativeBrokerPlugin: msalExt.NativeBrokerPlugin,
      PersistenceCreator: msalExt.PersistenceCreator,
      PersistenceCachePlugin: msalExt.PersistenceCachePlugin,
      DataProtectionScope: msalExt.DataProtectionScope,
    };
  } catch (err) {
    // Headless Linux hosts without libsecret-1.so.0 cannot dlopen keytar via
    // @azure/msal-node-extensions; degrade gracefully to in-memory cache + PKCE.
    log.warn('[auth/broker] @azure/msal-node-extensions unavailable; using in-memory cache', {
      msg: formatAuthFailure(err, 200),
    });
    return {
      PublicClientApplication: msalNode.PublicClientApplication,
    };
  }
}

export async function createBrokerCredential(
  cfg: BrokerConfig,
  deps: BrokerCredentialDeps = {},
): Promise<BrokerCredential> {
  const platform = deps.platform ?? process.platform;
  const openUrl = deps.openUrl ?? defaultOpenUrl;
  const {
    PublicClientApplication,
    NativeBrokerPlugin,
    PersistenceCreator,
    PersistenceCachePlugin,
    DataProtectionScope,
  } = await (deps.loadMsal ?? defaultLoadMsal)();

  let cachePlugin: InstanceType<NonNullable<typeof PersistenceCachePlugin>> | undefined;
  if (cfg.cacheDir && PersistenceCreator && PersistenceCachePlugin && DataProtectionScope) {
    try {
      await mkdir(cfg.cacheDir, { recursive: true });
      const persistence = await PersistenceCreator.createPersistence({
        cachePath: join(cfg.cacheDir, 'msal-token-cache.bin'),
        dataProtectionScope: DataProtectionScope.CurrentUser,
        serviceName: 'twin-msal-cache',
        accountName: `${cfg.tenantId}:${cfg.clientId}:${cfg.botAppId}`,
        usePlaintextFileOnLinux: false,
      });
      cachePlugin = new PersistenceCachePlugin(persistence);
    } catch (err) {
      log.warn('[auth/broker] OS-encrypted token cache unavailable; using in-memory cache', {
        msg: formatAuthFailure(err, 200),
      });
    }
  }

  let nativeBrokerPlugin: InstanceType<NonNullable<typeof NativeBrokerPlugin>> | undefined;
  if (platform === 'win32' && NativeBrokerPlugin) {
    try {
      const candidate = new NativeBrokerPlugin();
      if (candidate.isBrokerAvailable) {
        nativeBrokerPlugin = candidate;
      } else {
        log.warn('[auth/broker] Windows WAM broker unavailable; falling back to browser loopback PKCE');
      }
    } catch (err) {
      log.warn('[auth/broker] Windows WAM initialization failed; falling back to browser loopback PKCE', {
        msg: formatAuthFailure(err, 200),
      });
    }
  }

  const client = new PublicClientApplication({
    auth: { clientId: cfg.clientId, authority: `https://login.microsoftonline.com/${cfg.tenantId}` },
    ...(nativeBrokerPlugin ? { broker: { nativeBrokerPlugin } } : {}),
    ...(cachePlugin ? { cache: { cachePlugin } } : {}),
  });

  const openBrowser = async (url: string): Promise<void> => {
    const parsed = new URL(url);
    if (parsed.protocol !== 'https:') {
      throw new Error('Refusing to open non-HTTPS sign-in URL');
    }
    await openUrl(url);
  };

  const findMatchingAccount = async () => {
    const wantTenant = cfg.tenantId.toLowerCase();
    const wantOid = cfg.expectedOid.toLowerCase();
    const accounts = await client.getAllAccounts();
    return accounts.find((account) => {
      const tid = account.tenantId?.toLowerCase();
      const claimOid = (account.idTokenClaims as { oid?: string } | undefined)?.oid;
      const oid = (account.localAccountId || claimOid)?.toLowerCase();
      return tid === wantTenant && oid === wantOid;
    });
  };

  return {
    async getTokens(interactive, options) {
      if (interactive) {
        const result = await client.acquireTokenInteractive(
          nativeBrokerPlugin
            ? {
                scopes: OIDC_SCOPES,
                prompt: 'select_account',
                loginHint: cfg.expectedUpn,
                windowHandle: Buffer.alloc(0),
                openBrowser: async () => {
                  throw new Error('Unexpected browser fallback while Windows WAM is active');
                },
              }
            : {
                scopes: OIDC_SCOPES,
                prompt: 'select_account',
                loginHint: cfg.expectedUpn,
                openBrowser,
                successTemplate:
                  '<html><body><h2>Twin sign-in complete</h2><p>You can close this window and return to Twin.</p></body></html>',
                errorTemplate:
                  '<html><body><h2>Twin sign-in failed</h2><p>Return to Twin for details.</p></body></html>',
              },
        );
        if (!result?.idToken || !result.accessToken) {
          throw new Error('MSAL returned incomplete OIDC tokens');
        }
        return { idToken: result.idToken, accessToken: result.accessToken };
      }

      const account = await findMatchingAccount();
      if (account) {
        const result = await client.acquireTokenSilent({
          account,
          scopes: OIDC_SCOPES,
          forceRefresh: Boolean(options?.forceRefresh),
        });
        if (!result?.idToken || !result.accessToken) {
          throw new Error('MSAL returned incomplete OIDC tokens');
        }
        return { idToken: result.idToken, accessToken: result.accessToken };
      }

      if (nativeBrokerPlugin) {
        // Before an account is cached for this clientId, Windows WAM can still
        // sign in silently using the OS Primary Refresh Token (PRT).
        const result = await client.acquireTokenInteractive({
          scopes: OIDC_SCOPES,
          prompt: 'none',
          loginHint: cfg.expectedUpn,
          windowHandle: Buffer.alloc(0),
          openBrowser: async () => {
            throw new Error('Unexpected browser fallback during silent WAM sign-in');
          },
        });
        if (!result?.idToken || !result.accessToken) {
          throw new Error('WAM returned incomplete OIDC tokens');
        }
        return { idToken: result.idToken, accessToken: result.accessToken };
      }

      throw new InteractiveSignInRequired(
        'MSAL/WAM requires sign-in. Use the Twin Sign in button or `twin auth login`.',
      );
    },
  };
}

export class BrokerTokenSource implements TokenSource {
  private credential: Promise<BrokerCredential> | undefined;
  private cachedInteractiveTokens: { idToken: string; accessToken: string } | undefined;
  private session: { token: string; expiresAt: number } | undefined;
  lastPath: AuthPath = 'none';

  constructor(
    private readonly cfg: BrokerConfig,
    private readonly createCredential: (cfg: BrokerConfig) => Promise<BrokerCredential> = createBrokerCredential,
    private readonly fetchImpl: typeof fetch = fetch,
  ) {}

  private getCredential(): Promise<BrokerCredential> {
    return this.credential ??= this.createCredential(this.cfg);
  }

  private validateIdToken(idToken: string): { exp?: number } {
    const claims = decodeJwt(idToken);
    if (
      claims.tid !== this.cfg.tenantId || claims.oid !== this.cfg.expectedOid
      || claims.aud !== this.cfg.clientId
      || claims.iss !== `https://login.microsoftonline.com/${this.cfg.tenantId}/v2.0`
    ) {
      throw new Error('WAM signed in with an unexpected account, tenant or client');
    }
    return claims;
  }

  private isExpired(claims: { exp?: number }): boolean {
    return typeof claims.exp !== 'number' || !Number.isFinite(claims.exp) || claims.exp * 1000 <= Date.now();
  }

  async authenticate(): Promise<void> {
    this.session = undefined;
    try {
      const credential = await this.getCredential();
      this.cachedInteractiveTokens = await credential.getTokens(true);
    } catch (err) {
      this.reportError(err, true);
    }
  }

  async getToken(): Promise<TokenSet> {
    try {
      const credential = await this.getCredential();
      if (this.session && this.session.expiresAt - Date.now() > 60_000) {
        this.lastPath = 'broker';
        return this.tokenSet(this.session);
      }
      const fromInteractive = this.cachedInteractiveTokens !== undefined;
      let tokens = this.cachedInteractiveTokens ?? await credential.getTokens(false);
      this.cachedInteractiveTokens = undefined;
      let claims = this.validateIdToken(tokens.idToken);
      let forceRefreshed = false;

      const refreshSilentTokens = async (expiredMessage: string): Promise<void> => {
        tokens = await credential.getTokens(false, { forceRefresh: true });
        claims = this.validateIdToken(tokens.idToken);
        forceRefreshed = true;
        if (this.isExpired(claims)) {
          throw new InteractiveSignInRequired(expiredMessage);
        }
      };

      if (!this.session && this.isExpired(claims)) {
        if (!fromInteractive) {
          await refreshSilentTokens('WAM requires a current login identity; sign in again.');
        } else {
          throw new InteractiveSignInRequired('WAM requires a current login identity; sign in again.');
        }
      }

      const renewing = !!this.session;
      let result: { token: string; expiresAt: number };
      try {
        result = await this.exchange(renewing ? 'renew' : 'login', {
          botAppId: this.cfg.botAppId,
          accessToken: tokens.accessToken,
          ...(this.session ? { sessionToken: this.session.token } : { idToken: tokens.idToken }),
        });
      } catch (error) {
        if (!(error instanceof RejectedWamLogin)) throw error;
        if (error.action === 'login') {
          if (fromInteractive || forceRefreshed) {
            throw new Error('WAM session login rejected: INVALID_TOKEN');
          }
          await refreshSilentTokens('WAM login session is no longer valid; sign in again.');
          result = await this.exchange('login', {
            botAppId: this.cfg.botAppId,
            accessToken: tokens.accessToken,
            idToken: tokens.idToken,
          });
        } else {
          // /renew returned 401 INVALID_TOKEN (8-hour boundary or Relay restart key rotation).
          // Silently refresh MSAL tokens if needed and transparently re-establish /login.
          if (this.isExpired(claims)) {
            await refreshSilentTokens('WAM login session is no longer valid; sign in again.');
          }
          try {
            result = await this.exchange('login', {
              botAppId: this.cfg.botAppId,
              accessToken: tokens.accessToken,
              idToken: tokens.idToken,
            });
          } catch (loginError) {
            if (forceRefreshed || !(loginError instanceof RejectedWamLogin)) throw loginError;
            await refreshSilentTokens('WAM login session is no longer valid; sign in again.');
            result = await this.exchange('login', {
              botAppId: this.cfg.botAppId,
              accessToken: tokens.accessToken,
              idToken: tokens.idToken,
            });
          }
        }
      }
      this.session = result;
      this.lastPath = 'broker';
      log.info('[auth/broker] token acquired', {
        expiresOnIso: new Date(result.expiresAt).toISOString(),
        tokenType: 'wam-session', renewing,
      });
      return this.tokenSet(result);
    } catch (err) {
      return this.reportError(err);
    }
  }

  private tokenSet(session: { token: string; expiresAt: number }): TokenSet {
    return {
      accessToken: session.token, tokenType: 'wam-session', expiresAt: session.expiresAt,
      oid: this.cfg.expectedOid, upn: this.cfg.expectedUpn,
    };
  }

  private async exchange(action: 'login' | 'renew', body: Record<string, string>) {
    const base = new URL(this.cfg.relayUrl);
    if (base.protocol !== 'https:' && !(base.protocol === 'http:' && ['127.0.0.1', 'localhost'].includes(base.hostname))) {
      throw new Error('WAM session exchange requires HTTPS or an isolated loopback relay');
    }
    const response = await this.fetchImpl(new URL(`/api/auth/wam/${action}`, base), {
      method: 'POST', headers: { 'content-type': 'application/json' },
      body: JSON.stringify(body), redirect: 'error', signal: AbortSignal.timeout(20_000),
    });
    if (response.status === 404) {
      throw new Error('This relay does not support native MSAL sessions; upgrade the relay or enable TWIN_WAM_OIDC_ENABLED=true.');
    }
    const data: unknown = await response.json();
    if (!response.ok) {
      const code = data && typeof data === 'object' && 'error' in data ? String(data.error) : `HTTP ${response.status}`;
      log.warn('[auth/broker] session exchange rejected', { action, code });
      if (response.status === 401) this.session = undefined;
      if (response.status === 401 && code === 'INVALID_TOKEN') {
        throw new RejectedWamLogin(action, `Relay rejected the WAM ${action} session`);
      }
      throw new Error(`WAM session ${action} rejected: ${code}`);
    }
    if (!data || typeof data !== 'object' || !('token' in data) || !('expiresAt' in data)
      || typeof data.token !== 'string' || !data.token || data.token.length > 32_768
      || typeof data.expiresAt !== 'number' || !Number.isFinite(data.expiresAt) || data.expiresAt <= Date.now()) {
      throw new Error('Relay returned an invalid WAM session');
    }
    return { token: data.token, expiresAt: data.expiresAt };
  }

  private reportError(err: unknown, interactionAttempted = false): never {
    this.lastPath = 'none';
    const msg = err instanceof Error ? err.message : String(err);
    log.warn('[auth/broker] sign-in failed', { msg: msg.slice(0, 300) });
    if (!interactionAttempted && (
      (err instanceof Error && err.name === 'InteractionRequiredAuthError')
      || (err && typeof err === 'object' && 'errorCode' in err
        && INTERACTION_REQUIRED_CODES.has(String(err.errorCode)))
    )) {
      throw new InteractiveSignInRequired(
        'MSAL/WAM requires sign-in. Use the Twin Sign in button or `twin auth login`.',
      );
    }
    if (/AADSTS50011|redirect|reply url|redirect_uri/i.test(msg)) {
      throw new InteractiveSignInRequired(
        `MSAL sign-in requires the app registration ${this.cfg.clientId} to register Public Client redirect URIs ` +
        `(ms-appx-web://Microsoft.AAD.BrokerPlugin/${this.cfg.clientId} on Windows WAM and http://localhost for browser PKCE). ` +
        'Ask the relay administrator to configure them.',
      );
    }
    throw err;
  }

  async ensureToken(): Promise<TokenSet> {
    return this.getToken();
  }

  invalidateRejectedToken(): void {
    if (this.session) this.session.expiresAt = 0;
  }

  async clearCache(): Promise<void> {
    // Drop this credential's active account; do not sign the user out of Windows.
    this.credential = undefined;
    this.cachedInteractiveTokens = undefined;
    this.session = undefined;
    this.lastPath = 'none';
  }
}

/**
 * Native MSAL primary token source (Windows WAM / cross-platform loopback PKCE
 * with OS-encrypted persistent cache and silent auto-renewal), with optional
 * Azure CLI fallback when explicitly provided. Only explicit sign-in may prompt.
 */
export class ChainedTokenSource implements TokenSource {
  lastPath: AuthPath = 'none';
  private interactiveAllowed = false;
  private usedInteractive = false;

  constructor(
    private readonly broker: BrokerTokenSource | null,
    private readonly az: TokenSource | null = null,
  ) {}

  /** Whether this instance has an interactive MSAL sign-in path (WAM on Windows, loopback PKCE cross-platform). */
  get interactiveAvailable(): boolean {
    return this.broker !== null;
  }

  /** Called by the explicit sign-in trigger so the next getToken may prompt. */
  enableInteractive(): void {
    this.interactiveAllowed = true;
    this.az?.invalidateRejectedToken?.();
    this.broker?.invalidateRejectedToken();
  }

  invalidateRejectedToken(): void {
    this.az?.invalidateRejectedToken?.();
    this.broker?.invalidateRejectedToken();
  }

  async getToken(): Promise<TokenSet> {
    const interactiveAllowed = this.interactiveAllowed;
    this.interactiveAllowed = false;
    this.lastPath = 'none';

    if (this.broker) {
      try {
        const token = await this.broker.getToken();
        this.usedInteractive = true;
        this.lastPath = 'broker';
        return token;
      } catch (brokerError) {
        if (!(brokerError instanceof InteractiveSignInRequired)) throw brokerError;
        if (interactiveAllowed) {
          log.info('[auth] attempting user-triggered native MSAL sign-in');
          await this.broker.authenticate();
          const token = await this.broker.getToken();
          this.usedInteractive = true;
          this.lastPath = 'broker';
          return token;
        }
        if (this.az) {
          try {
            const t = await this.az.getToken();
            this.lastPath = 'az';
            return t;
          } catch {
            // Fall through to native MSAL sign-in guidance.
          }
        }
        throw brokerError;
      }
    }

    if (this.az) {
      const t = await this.az.getToken();
      this.lastPath = 'az';
      return t;
    }

    throw new InteractiveSignInRequired(
      'Sign-in required. Use the Twin Sign in button or `twin auth login`.',
    );
  }

  async ensureToken(): Promise<TokenSet> {
    return this.getToken();
  }

  async clearCache(): Promise<void> {
    this.interactiveAllowed = false;
    this.usedInteractive = false;
    this.lastPath = 'none';
    await this.az?.clearCache();
    await this.broker?.clearCache();
  }
}
