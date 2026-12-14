# Twin Protocol (`protocol/`)

Type-only contract definitions shared by `twin-main` (local Twin agent) and
`twin-relay` (Azure Relay/Portal) over the `/twin` Socket.IO namespace.

All files here are `.d.ts` declarations. They compile away completely and add
zero runtime imports or dependencies to either package.

## Files and scope

| File | Scope |
|---|---|
| `relay.d.ts` | Core `/twin` Socket.IO handshake, capabilities, rich inbound `activity`, outbound `sendActivity` / `updateActivity` / `deleteActivity` / `reactActivity`, `sendResult`, `readMembers` / `membersResult`, `readChannelMetadata`, `ping` / `pong`, `kick`, `command` / `commandResult`, `botProfile`, `teamsCommand`, and core typed event maps (`CoreRelayToMainEvents`, `CoreMainToRelayEvents`). |
| `peer.d.ts` | Twin Peer `/twin` Socket.IO contracts (`getPeerNetworkEligibility`, `listPeers`, `sendPeerMessage`, `startPeerTask`, `getPeerTask`, `listPeerTasks`, `cancelPeerTask`, `peerTaskUpdate`, `peerMessage`, `peerTask`, `peerTaskProbe`, `peerTaskCancel`, `peerDeliveryAccepted`, `peerDeliveryFailed`), A2A task snapshot wire views (`PeerTaskSnapshot`), directory/capability-card shapes, and typed event maps (`PeerRelayToMainEvents`, `PeerMainToRelayEvents`). |
| `twin-config.d.ts` | Portable `twin-config.json` v1 onboarding manifest (`TwinConfigManifest` producer shape and backward-compatible `TwinConfigManifestInput` reader shape). |

## Core event summary

| Event | Direction | Response / correlation | Notes |
|---|---|---|---|
| Handshake `auth` | Main -> Relay | Socket.IO connect / `connect_error` | Standard Entra access token (omitted `tokenType`) is the baseline. `auth.version` is informational software version, not protocol negotiation. |
| `relayCapabilities` | Relay -> Main | None | String array of optional Relay capabilities (e.g. `chat-threads-v1`, `owner-targeted-cards-v1`); cleared on disconnect. |
| `activity` | Relay -> Main | Optional Socket.IO ACK `{ ok: boolean }` (45s) | `activity-ack-v1` confirms local admission or terminal handling, not model completion. The short-lived `attachmentToken` stays outside `activity`. |
| `sendActivity`, `updateActivity`, `deleteActivity`, `reactActivity` | Main -> Relay | `sendResult` by `requestId` | Teams resource ID (`messageId`) confirms message delivery; typing returns no `messageId`. Timeout (30s) is an unknown outcome, not proof of non-delivery. |
| `readMembers` | Main -> Relay | `membersResult` by `requestId` | Default raw page size 200 (50..500); chats are nonpaged. Opaque cursors expire after 5 minutes. |
| `readChannelMetadata` | Main -> Relay | Socket.IO ack callback | Returns `{ metadata }` or `{ error }`. |
| `ping` / `pong` | Main <-> Relay | Paired `ts` | Liveness only. |
| `kick` | Relay -> Main | None | Disconnect reason (`NEW_CONNECTION`, `INVALID_TOKEN`, `NOT_OWNER`, `SHUTDOWN`, `BOT_DISABLED`, `ADMIN_KICK`, `DEPROVISIONED`, `AUTH_POLICY_CHANGED`). |
| `command` / `commandResult` | Relay <-> Main | Best-effort `requestId` | `commandResult.ok` confirms acceptance before update/restart execution, not completion. |
| `botProfile` | Relay -> Main | None | Display name, optional base64 PNG icon, optional `teamsAppVersion` / `teamsAppUpdateReason`. |
| `teamsCommand` | Relay -> Main | Socket.IO ack callback (`TeamsCommandReply`) | Owner-only native `/command` RPC (120s deadline). Gated by `teams-commands` (and `teams-command-images` / `chat-threads-v1`). |

### Inbound activity replay

Deploy Relay first, then Main. Either mixed pair still uses one-way delivery.
With both updated, Main sends `auth.caps` including `activity-ack-v1` and an
opaque `activityStoreId` identifying its local receipt database. This ID
never authorizes a socket. Relay retains live and drained activities until a
positive ACK. Timeout, negative ACK or disconnect leaves the original item
for the next authenticated connection of the same bot, owner and receipt
store. Never downgrade an uncertain delivery to a one-way send. A previously
unsent offline item can still drain to an older client.

The in-memory queue holds 256 activities per bot (oldest evicted first) for
10 minutes from receipt, not across Relay restarts or workers. Main coalesces
concurrent retries and records completed receipts in `seen_activities` before
ACK. Message identity includes bot, tenant, conversation and Teams ID; other
events use `deliveryId` because they can reuse a message ID. This is not an
atomic transaction with external side effects or recovery of interrupted turns.

## Peer event summary (`peer.d.ts`)

Peer operations preserve the existing A2A task/message mapping without requiring `@a2a-js/sdk` in `twin-main`. When Peer is disabled or unconfigured, ordinary Teams delivery is unaffected.

| Event | Direction | Response / correlation | Notes |
|---|---|---|---|
| `getPeerNetworkEligibility` | Main -> Relay | Socket.IO ack (`PeerResult`) | Evaluated against the authenticated bot owner, never a caller-supplied owner. |
| `listPeers` | Main -> Relay | Socket.IO ack (`PeerResult`) | Directory entries preserve optional `online`, `iconUrl`, `capabilityCard`, and Relay management metadata. |
| `sendPeerMessage`, `startPeerTask` | Main -> Relay | Socket.IO ack (`PeerResult`) | Correlated by `requestId`; returns `{ acknowledgement }` (including optional `peerStatus`, `teamsMessageId`, and accepted `peerMessageId` on `sendPeerMessage`, plus optional outbound `replyTo`) or A2A `{ task }`. |
| `getPeerTask`, `listPeerTasks`, `cancelPeerTask`, `peerTaskUpdate` | Main -> Relay | Socket.IO ack (`PeerResult`) | Task inspection, paging, scope-bound cancellation, and ordered status updates (`sequence` 1 or 2). |
| `peerMessage`, `peerTask` | Relay -> Main | Socket.IO ack (`PeerAckResult`, 30s) | Runtime durable admission acknowledgement, not task completion. `peerMessage` preserves optional A2A `message` JSON. |
| `peerTaskProbe` | Relay -> Main | Socket.IO ack (`PeerTaskProbeResult`, 10s) | Checks whether a working task is still known locally after reconnect; unknown tasks are never blindly re-executed. |
| `peerTaskCancel` | Relay -> Main | Socket.IO ack (`PeerTaskCancelResult`, 20s) | Best-effort runtime stop confirmation, distinct from HTTP abort or user `/stop`. |
| `peerDeliveryAccepted` | Relay -> Main | None | Reports per-target Peer acceptance (`peerMessageId`, `peerRequestId`, `contextId`) after a committed Teams post without delaying `sendResult`. Advertised via `peer-delivery-receipts-v1`. |
| `peerDeliveryFailed` | Relay -> Main | None | Reports post-Teams Peer forwarding failures or rate limits without turning a posted Teams message into `SEND_FAILED`. |

## Versioning and upgrade compatibility

Keep three concepts independent:

1. `auth.version` — client software version (`twin-main/package.json`).
2. `twin-config.json.version` — onboarding manifest format version (`1`).
3. Protocol documentation/declarations — extracted without introducing a new mandatory protocol-version handshake or wire envelope.

### Supported combinations

Because the protocol extraction preserves the existing wire format, authentication checks, and optional-field tolerance, **either component may upgrade first** with no configuration or data migration:

| Combination | Expected behavior |
|---|---|
| **Old Main + New Relay** | New Relay accepts older `auth` shapes without optional metadata and skips capability-gated features (`activity-ack-v1`, `teams-commands`, `chat-threads-v1`, `update`) when absent from `auth.caps`. |
| **New Main + Old Relay** | New Main accepts `activity` without an ACK callback, accepts saved v1 `twin-config.json` bundles (including manifests omitting `ownerDisplayName`, `issuedTo`, or `issuedAt`), and fails closed with `RELAY_UPGRADE_REQUIRED` if an optional Relay capability (`chat-threads-v1`, `owner-targeted-cards-v1`) is not advertised. |
| **New Main + New Relay** | Full core + capability-gated behavior, verified with cross-package contract tests in `twin-main/test/protocol-core-contract.test.mjs` and `twin-relay/test/protocol-core-contract.test.mjs`. |

Unknown or missing capability tokens never imply support and never silently change delivery audience (private vs. public).
