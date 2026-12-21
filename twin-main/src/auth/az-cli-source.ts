// Copyright (c) Microsoft Corporation.
// Licensed under the MIT License.

// Reuses the user's existing `az login` session via @azure/identity's
// AzureCliCredential — the official SDK helper. It handles all the platform
// quirks (Windows `az.cmd`, token caching, expiry, error messaging) so we
// don't have to.
//
// This is the default path; interactive-source.ts provides explicit WAM sign-in.
//
// Token semantics:
//   - The AAD access token returned has `appid` = Azure CLI's client id
//     (04b07795-8ddb-461a-bbee-02f9e1bf7b46), not the bot's clientId. That's
//     fine — the relay's WS handshake validates the token's tenant, audience
//     (api://<botAppRegClientId>), and `scp=twin.connect`, then independently
//     looks up the bot by `botAppId` from the handshake and checks
//     `bot.ownerOid === token.oid`. So the user identity (oid) is what gates
//     access, and that matches regardless of token source.

import { log } from '../log.js';
import {
  createAzureCliCredential,
  getAzureCliToken,
  invalidateAzureCliToken,
  type AzureCliTokenCredential,
} from './azure-cli-path.js';

/** Preserve the actionable failure line when CLI tools emit multi-line tracebacks. */
export function formatAuthFailure(err: unknown, maxLen = 300): string {
  const raw = (err instanceof Error ? err.message : String(err ?? '')).trim();
  if (!raw) return 'unknown authentication error';
  const lines = raw.split(/\r?\n/).map(line => line.trim()).filter(Boolean);
  let summary = raw;
  if (lines.length > 1) {
    let diagnosticIndex = -1;
    for (let i = lines.length - 1; i >= 0; i--) {
      if (/^(?:ERROR:|PermissionError:|OSError:|FileNotFoundError:|RuntimeError:|ValueError:|ImportError:|ModuleNotFoundError:|AADSTS\d+|\[?WinError\b)/i.test(lines[i])) {
        diagnosticIndex = i;
        break;
      }
    }
    summary = diagnosticIndex >= 0
      ? lines.slice(diagnosticIndex).join(' | ')
      : lines.slice(-2).join(' | ');
  }
  return summary.length > maxLen ? `${summary.slice(0, maxLen - 1)}…` : summary;
}

/** Thrown when the user needs to refresh their `az login` session. */
export class InteractiveSignInRequired extends Error {
  constructor(msg: string) { super(msg); this.name = 'InteractiveSignInRequired'; }
}

/** Common shape returned by the token source. */
export interface TokenSet {
  accessToken: string;
  /** Explicit discriminator for experimental identity or application-session credentials. */
  tokenType?: 'oidc' | 'wam-session';
  /** epoch ms when accessToken expires. */
  expiresAt: number;
  /** AAD oid claim of the user the token was issued for. */
  oid?: string;
  upn?: string;
}

/** Which auth path produced (or would produce) the current token. */
export type AuthPath = 'az' | 'broker' | 'none';

/**
 * Pluggable token source. Both `AzCliTokenSource` and the chained/interactive
 * sources implement this so the relay client and server are agnostic to which
 * sign-in path is active.
 */
export interface TokenSource {
  invalidateRejectedToken?(): void;
  getToken(): Promise<TokenSet>;
  ensureToken(): Promise<TokenSet>;
  clearCache(): Promise<void>;
  /** Best-effort label of the last path used (for status + preflight log). */
  readonly lastPath?: AuthPath;
}

export interface AzCliConfig {
  /** AAD scope as stored in the bundle, e.g. `api://<guid>/twin.connect`.
   *  AzureCliCredential.getToken takes a scope WITH the trailing scope name
   *  or `/.default`. We pass the bundle's scope through unchanged. */
  scope: string;
  tenantId: string;
  /** Expected user oid (from bundle's ownerOid). Surfaced in TokenSet so the
   *  caller can check identity. We don't decode the access token here — the
   *  relay validates oid server-side. */
  expectedOid: string;
  expectedUpn?: string;
}

export class AzCliTokenSource implements TokenSource {
  private readonly credential: AzureCliTokenCredential;
  private readonly scopeForCredential: string;

  constructor(private readonly cfg: AzCliConfig) {
    this.credential = createAzureCliCredential({ tenantId: cfg.tenantId });
    // AzureCliCredential strips `/.default` then passes the result to
    // `az account get-access-token --resource <...>`. Our bundle stores
    // scope as `api://<guid>/twin.connect`, but az's `--resource` expects
    // just the resource URI (`api://<guid>`). So we convert any non-default
    // scope-name suffix to `.default` before handing off.
    this.scopeForCredential = cfg.scope.endsWith('/.default')
      ? cfg.scope
      : `${cfg.scope.replace(/\/[^/]+$/, '')}/.default`;
  }

  async getToken(): Promise<TokenSet> {
    try {
      const tok = await getAzureCliToken(this.credential, this.scopeForCredential);
      if (!tok) throw new InteractiveSignInRequired('az returned no token');
      log.info('[auth/az-cli] token acquired', { expiresOnIso: new Date(tok.expiresOnTimestamp).toISOString() });
      return {
        accessToken: tok.token,
        expiresAt: tok.expiresOnTimestamp,
        oid: this.cfg.expectedOid,
        upn: this.cfg.expectedUpn,
      };
    } catch (err) {
      const msg = (err as Error).message ?? String(err);
      const summary = formatAuthFailure(err);
      log.warn('[auth/az-cli] getToken failed', { msg: summary });
      if (/not installed|not on PATH|not logged in|az login|CredentialUnavailableError/i.test(msg)) {
        throw new InteractiveSignInRequired(`az CLI not ready: ${summary}`);
      }
      throw err;
    }
  }

  async ensureToken(): Promise<TokenSet> {
    return this.getToken();
  }

  invalidateRejectedToken(): void {
    invalidateAzureCliToken(this.scopeForCredential, this.cfg.tenantId);
  }

  async clearCache(): Promise<void> {
    invalidateAzureCliToken(this.scopeForCredential, this.cfg.tenantId);
  }
}
