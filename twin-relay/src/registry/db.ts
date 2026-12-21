// Copyright (c) Microsoft Corporation.
// Licensed under the MIT License.

// Registry types. Storage drivers live in json-backend.ts and table-backend.ts,
// selected by boot.ts.
//
// active/disabled are the owner's availability state. pending,
// deprovisioning, and deprovisioned are lifecycle states.
export type BotStatus = 'active' | 'pending' | 'disabled' | 'deprovisioning' | 'deprovisioned';

/**
 * How the bot's Azure resources came into being:
 *  - 'auto'   = portal ran createUami + createAzureBot + enableTeamsChannel on
 *               the user's behalf. Deprovision deletes those resources.
 *  - 'manual' = the user (or another team) created the UAMI + Azure Bot +
 *               Teams channel outside this portal and registered the result
 *               here. Deprovision only removes the registry row — the user's
 *               Azure resources are left intact.
 *
 * Optional in BotRow so legacy rows (written before this field existed) load
 * cleanly; defaulted to 'auto' at the repo layer.
 */
export type ProvisioningMode = 'auto' | 'manual';

/**
 * Wire representation — what we persist (JSON file or Azure Table row).
 * Buffers (icon PNGs) become base64 strings at this backend-neutral boundary;
 * the Table backend writes them as Edm.Binary and the JSON backend keeps the
 * string. Null when unset.
 */
export interface BotRow {
  ownerOid: string;
  ownerUpn: string;
  ownerDisplayName: string;
  botAppId: string;
  uamiName: string;
  uamiResourceId: string;
  azureBotName: string;
  azureBotResourceId?: string;
  displayName: string;
  manifestId: string;
  /** Monotonic per-bot counter incremented when Teams-visible branding changes. */
  manifestRevision?: number;
  iconColor: string | null;
  iconOutline: string | null;
  /**
   * Optional preset slug (e.g. "robot"). When set, the relay's teams-zip
   * reads color-192.png + outline-32.png from disk under
   * twin-relay/public/preset-icons/<slug>/ instead of from iconColor/
   * iconOutline. This keeps bundled Fluent Emoji PNGs out of each registry
   * row. Custom uploads use 64 KiB Edm.Binary icon properties; missing /
   * unknown slugs fall back to defaults.
   */
  presetSlug?: string | null;
  status: BotStatus;
  /** Teams checklist retained on the registration after retirement. */
  retirementJson?: string;
  /** Optional for backward compatibility — defaulted to 'auto' on load. */
  provisioningMode?: ProvisioningMode;
  /** Owner preference; absent on legacy rows means false. */
  presenceNotificationsEnabled?: boolean;
  /** Explicit initial Peer reception for bots created after the Peer rollout. */
  peerReceptionEnabled?: boolean;
  /** Eligibility auto-enable completed; later owner choices must be preserved. */
  peerReceptionEligibilityApplied?: boolean;
  /** Admin-only Peer kill switches; absent legacy values allow existing policy. */
  adminPeerSendEnabled?: boolean;
  adminPeerReceiveEnabled?: boolean;
  /** Admin override; missing/null inherits active/disabled status. */
  adminEnabled?: boolean | null;
  /** Owner-authored business card JSON. Private drafts remain on the owning relay. */
  capabilityCardJson?: string;
  /** Last card version confirmed at Peer; 0 confirms withdrawal. */
  capabilityCardSyncedVersion?: number;
  /** Backend concurrency token; never persisted as a data property. */
  revision?: string;
  /**
   * ms-since-epoch of the last successful managed-identity activity refresh
   * (an ARM token minted AS this bot's UAMI to keep it out of the "unused
   * identity" governance report). Unset until the first refresh.
   */
  lastRefreshedAt?: number;
  createdAt: number;
  updatedAt: number;
}
