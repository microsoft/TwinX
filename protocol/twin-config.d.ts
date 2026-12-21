// Copyright (c) Microsoft Corporation.
// Licensed under the MIT License.

// Shared onboarding configuration manifest (`twin-config.json`, format version 1)
// exchanged between twin-relay (producer) and twin-main (consumer).
//
// Format version 1 is independent of the client software version (`auth.version`)
// and the protocol specification revision. Possession of this manifest does not
// grant connection authorization; the Relay enforces Entra identity and bot ownership.

/** Complete `twin-config.json` v1 payload produced by twin-relay. */
export interface TwinConfigManifest {
  version: number;
  ownerOid: string;
  ownerUpn: string;
  ownerDisplayName: string;
  displayName: string;
  botAppId: string;
  /** WS endpoint the local agent connects to. */
  relayUrl: string;
  /** Public HTTPS base URL of the shared relay. */
  relayPublicBaseUrl: string;
  aadTenantId: string;
  aadAudience: string;
  aadScope: string;
  createdAt: number;
  issuedTo: string;
  issuedAt: number;
}

/**
 * Backward-compatible reader view accepted by twin-main's bundle importer.
 * Preserves compatibility with v1 manifests that omit `ownerDisplayName`,
 * `issuedTo`, or `issuedAt`.
 */
export type TwinConfigManifestInput =
  Omit<TwinConfigManifest, 'ownerDisplayName' | 'issuedTo' | 'issuedAt'> &
  Partial<Pick<TwinConfigManifest, 'ownerDisplayName' | 'issuedTo' | 'issuedAt'>>;
