# Twin Peer Service

Central Node 24 service for scope-bound Twin peer discovery and A2A message
routing with durable metadata and temporary in-memory content. It uses Express, A2A Protocol v1.0 JSON-RPC, Microsoft Entra
bearer authentication, and Azure Tables with token credentials. It has no
Service Bus or secret-based authentication.

Deployment resolves the current worktree's exact Git revision and records it
in the package marker and `PEER_BUILD_SHA`, so health/boot evidence identifies
the deployed code rather than retaining a prior deployment's revision.

## Embedding the native runtime locally

`createPeerRuntime` in `src/runtime.ts` shares HTTP/A2A, authentication checks,
service logic, membership refresh and delivery/task workers between production
and local embedded tests. The host supplies storage and outbound credentials. Cloud boot
continues to use `AzureTablePeerStore` and token credentials; local execution
uses synthetic issuer/transport boundaries and `SqlitePeerStore`.

The local SQLite adapter retains bot/card authority, participation, scope
metadata, message/task metadata and attempts across reopening, but not input or
result content. It commits versioned
whole-state snapshots using the existing memory-store semantics, rejects stale
writers and rolls back in-memory mutations when a write fails. It is intended
for bounded, single-run test data, not production throughput or Azure Table
ETag/RBAC equivalence. No new SQLite dependency is installed; Node 24 provides
the database API. Runtime shutdown pauses scheduling and drains active workers
before the embedding host closes its local database.

## API

Public endpoints:

- `GET /healthz`
- `GET /.well-known/agent-card.json`

All other endpoints require an Entra access token whose issuer is the configured
tenant, whose audience is `PEER_AAD_AUDIENCE`, and which has `oid` and `tid`
claims.

- `PUT /v1/bots/:botId` — register or update
  `{ "homeRelayUrl", "displayName", "iconUrl"?, "ownerOid"?, "acceptPeerMessages"? }`. `ownerOid` is the
  human owner's directory object ID reported by the authoritative home Relay.
  `acceptPeerMessages` is used only to initialize a Bot whose reception preference
  has not previously been initialized. The first registration binds
  the bot to the authenticated relay OID; only that OID can update it. Registration
  never writes or clears the bot's capability card or reception preference.
- `GET /v1/bots/:botId/reception` and `PUT /v1/bots/:botId/reception` with
  `{ "enabled": true|false }` read/write the Bot-level reception preference for
  the owning Relay.   The preference is stored with an explicit version and defaults to
  disabled when absent, including legacy records. Disabling rejects new Peer text and Task admission; it
  does not cancel running work or suppress ordinary Teams message delivery. The
  rollout may send `{ "enabled": true, "automatic": true }`; this applies once
  and cannot replace a later explicit owner choice.
- `GET /v1/bots/:botId/capability-card` — private authoritative card read for the
  owning Relay. Draft content and publication state are returned only here.
- `PUT /v1/bots/:botId/capability-card` — expected-version card update for the
  owning Relay. Peer assigns the next version and timestamps.
- `PUT /v1/bots/:botId/capability-card/migration` — idempotent legacy import.
  A lower or equal legacy version never overwrites the authoritative card.
- `PUT /v1/participation` — report
  `{ "botId", "scopeId", "active": true|false }` for an owned bot.
- `GET /v1/peers?botId=...&scopeId=...` — list `botId`, display metadata, and
  only the published projection of an owner-declared capability card
  for bots reporting the same scope. The querying bot must be owned by the
  caller and participating in that scope. Display metadata comes from the stored
  Bot directory. **By default no presence is queried** and `online` is `null`.
  Add `&includePresence=true` for a home-relay WebSocket connection snapshot
  (`true` connected / `false` confirmed disconnected). Presence groups qualified
  bots by normalized home Relay URL origin (including `/peer/a2a` registrations)
  and POSTs `{ botIds, scopeId }` to `/peer/directory/bots`: one HTTP request per
  origin up to 100 IDs, then sequential chunks of at most 100. Each request has
  a three-second timeout. The response is `{ bots: [{ botId, displayName, online }] }`.
  The Relay validates bounded unique IDs, registered local bots and the configured
  Peer caller for the exact scope once per batch, after existing bearer auth.
  Directory qualification remains authoritative in Peer; this is not a new
  membership probe. Partial responses leave missing bots unknown. Failed,
  malformed or unavailable/old batch endpoints leave that batch `null`, log
  `online.batch.read.failed`, and never trigger single-bot fallback or remove peers.
  This is separate from declared capability availability
  and does not authorize or guarantee message delivery. The projection includes
  `acceptPeerMessages` and, when both owner identities are known, relative
  `sameOwner`. Same-owner entries also include `homePortalUrl`; raw owner OIDs
  and Relay ingress endpoints are never included.

  A home Relay can explicitly mark a cached retired bot with
  `{ botId, online: null, status: "deprovisioned" }`. Presence-enabled directory
  responses omit only these confirmed retired entries; other valid snapshots
  remain available. A retired querying source is denied. Partial/missing replies,
  malformed markers, timeouts and authorization failures do not imply retirement
  and never remove otherwise eligible peers. Stored identities, cards, tasks and
  participation history are not deleted. Basic no-presence lookups still add no
  home-Relay requests and retain their previous behavior.

- `PUT /v1/bots/:botId/scopes/:scopeId/display-name` — save a shared Portal-only
  display-name override for one exact scope. Peer checks the caller's Bot
  ownership and participation before writing. The Teams title, IDs, URLs, and
  routing are unchanged.
- `POST /a2a` — A2A v1.0 JSON-RPC `SendMessage`, `GetTask`, paginated
  `ListTasks`, and cooperative `CancelTask`.

### Directory presence callers and mixed versions

- Main inbound Teams/Peer events still refresh names, capability cards and
  conversation members on every existing refresh call, without presence.
  Session creation, capability-skill snapshots, ordinary sends, Task admission
  and Task-result name/eligibility checks also use the basic path.
- Explicit `peer_network` directory tools (including V2 and read-only adapters)
  and the Portal visible directory opt in. Portal stale-membership requalification
  does not need presence. No heartbeat/idle inference, cache or roster TTL change.
- Main WS `listPeers` uses optional boolean `includePresence` (default false);
  Relay forwards it as `true`/`false` to Peer HTTP. Older clients that omit it
  intentionally get unknown from upgraded services; upgrade main for tool
  snapshots. Existing eligibility/message behavior remains intact.
- Upgrade home Relays first for batch support, then Peer, then main. New Peer
  plus old Relay returns unknown, not offline, while retaining eligible peers.
  Old Peer services ignore the query flag and can still perform N single-bot
  reads; old source Relays can drop the WS flag. Consequently **Relay-only
  deployment does not activate the full optimization**. All three components
  must be upgraded for the requested end-to-end behavior.
- The single-bot Relay GET endpoint remains compatible. No schema migration,
  new dependency, published client version or saved configuration change.
- For retired-entry filtering, upgrade the home Relay first, then the Peer
  service. Old Peer clients treat the additive marker as unknown for that one
  entry while retaining valid peers; new Peer plus old Relay keeps old failed
  batches unknown and does not guess which bot retired. No Portal code upgrade
  or datastore migration is required for the filtered response.

### Message and Task transport

`SendMessageRequest.metadata` must contain these string values:

- `twin.peer.senderBotId`
- `twin.peer.targetBotId`
- `twin.peer.scopeId`

The incoming standard A2A `Message.messageId` is the durable idempotency key.
Reusing it with identical content returns the same result; reusing it with
different content is rejected. Normal sends return a standard `Message`
acknowledgement. A send with `configuration.returnImmediately=true` durably
creates and immediately returns a standard `Task` in `SUBMITTED`.

Ordinary model text uses twin-main's normal committed reply path. twin-main
renders verified current-conversation mention tokens into Bot Framework mention
entities. The source Relay first posts to Teams and requires its real message ID,
then classifies those entities and submits one standard A2A `Message` per target
Bot other than itself. Peer checks sender and recipient membership before
accepting it. Human mentions and self-references remain
Teams-only. Peer never parses mention markup, and Peer inbound text is not
implicitly returned to its sender: a model must explicitly mention a verified
Peer bot in its normal reply to route another message.

The committed reply event ID plus target bot ID forms the stable per-target
submission key (hashed when necessary to stay within protocol limits). This
deduplicates backend retries. Teams display and backend delivery remain distinct
states: backend acceptance does not claim final runtime delivery or exactly-once
external effects. Teams failure prevents forwarding; Peer failure after Teams
success is logged separately and never changes the successful Teams result.
There is no new Relay outbox, forwarding replay, or failure recovery. Existing
retries for messages already accepted by Peer and destination Relay remain.

For channels, membership and service routing use the bare channel ID, not its
threads. Delivery uses `twin.peer.conversationId` in Message metadata with the
full `channel;messageid=root` address. Existing posts retain their root; newly
created posts use the ID returned by Teams. A recipient need not have visited
that thread: its Relay derives addressing only from that Bot's authenticated
same-channel context. Threads keep separate runtime sessions and histories.
This channel support covers ordinary text Messages; tracked Tasks keep their
existing protocol and are not part of this channel rollout.

Peer lazily caches Team/Channel metadata from the Bot's home Relay's authenticated
`GET /peer/channel-metadata` endpoint for ten minutes, in existing ScopeMetadata
rows. Refresh is nonblocking and failures retain previous names. A manual alias
is stored separately; absent default-channel names are not invented as "General".

Workers forward the original standard `Message` to the target bot's registered
`homeRelayUrl` with A2A v1.0 JSON-RPC `SendMessage`. For a tracked Task, Peer
stores the destination execution Task ID and polls standard `GetTask`, mapping
status, history, and Artifacts back to the source-facing Task. It obtains an
access token for `PEER_RELAY_AUDIENCE` using `ManagedIdentityCredential` when a
client ID is configured, otherwise `DefaultAzureCredential` (including local
Azure CLI credentials).

### Optional sender-owner delivery metadata

`PEER_SEND_OWNER_OID` controls whether Message and Task delivery add
`twin.peer.senderOwnerOid`. It defaults to `false`, including when unset.
With the switch off, the field is absent from routing metadata, even when
the sender registration already has an owner.

When enabled, delivery reads the existing sender registration at dispatch
and adds its optional `ownerOid`. Source submissions cannot provide this
identity. Receiving relays validate it, preserve it in the existing inbox/task
records, and forward it as optional `senderOwnerOid` to the runtime. No new
lookup API, cache, table, display-name field, or risk policy is introduced.

Rollout:

1. Deploy Peer with `PEER_SEND_OWNER_OID=false` while upgrading receiving relays.
2. Deploy owner-field support to every receiving relay before enabling emission.
3. Set the Peer App Service setting `PEER_SEND_OWNER_OID=true`; changing this
   setting restarts Peer so the new value is loaded.

The deployment script writes `false` when this setting is absent, and preserves
an explicitly configured `true` or `false` on later deployments. Invalid values
fail configuration/deployment rather than silently enabling or disabling it.
To stop emission again, set it to `false`.

Older runtimes may ignore the additional optional field and retain their
existing behavior; this alone does not give them owner-aware risk handling.
The default-off switch also protects older relays that reject unknown metadata.

## Storage and delivery

Relationships are incremental: real authenticated Teams messages and positive
installation events update the existing Participation table and invalidate that
chat's memory cache immediately. Chat caches read the database on first access,
expire after ten minutes and are refreshed by a ten-minute background sweep.
There is no global historical Relay-reference scan. Quiet Bots do not expire.

On a missing querying/sending Bot, Peer calls its owning Relay's authenticated
`POST /peer/membership/probe`. A per-bot/chat memory timestamp is set before the
call, preventing another probe for ten minutes, including concurrent requests.
Success persists the relationship. Failures are logged and callers receive the
same "You do not currently belong to this chat" denial. Genuine inbound reports
bypass the cooldown and cannot be overwritten by a stale probe/cache read.
Recipient misses are not probed. Restart resets cooldowns; separate Peer
processes have independent cooldowns/caches. No new database or people cache
is used. Exit/uninstall revocation is deferred: old members may still receive
Peer traffic. Accepted durable deliveries do not repeat membership checks.

Production always uses `@azure/data-tables` with a token credential:

- `<prefix>Bots` stores immutable relay ownership, home-relay routing, and the
  authoritative full capability card. Private drafts never leave owner-scoped
  card endpoints; directory reads receive only published projections.
- `<prefix>Participation` stores bot reports partitioned by scope and one
  reserved metadata row per scope for its manual Portal display-name override.
  Participation refreshes never replace that override.
- `<prefix>Messages` stores message IDs, routing, hashes, delivery status and
  attempts, with empty `payloadJson` and fixed error codes rather than exception text.
- `<prefix>Tasks` stores source-facing Task state, the destination execution
  binding and retry/lease state. `payloadJson` is empty; `taskJson` keeps the
  envelope/status/metadata but no history, Artifacts or status-message content.

The existing table/field shapes and optimistic-concurrency contracts remain.
Azure Table bodies live only in a bounded process-local cache (16 MiB and 1,000
entries shared by messages and Tasks), with explicit capacity failures instead
of evicting other work. Message retention ends at its delivery deadline and
releases on terminal delivery; active Task content expires after 24 hours,
terminal Task content after 15 minutes. A duplicate never restores lost input.
After restart, a missing message/input fails tracking without re-execution;
known execution IDs can still be polled. Task status/cancellation and durable
deduplication remain available, but full results may be unavailable.
See the [Relay content policy](../twin-relay/RUNBOOK.md#ordinary-peer-message-delivery-expiry)
for cross-component cutover and historical-data limits.

Workers claim a message with an ETag and a lease. Delivery retries use bounded
exponential backoff, stop at `PEER_MAX_ATTEMPTS`, and expire at
`PEER_MESSAGE_TTL_MS`. The in-memory implementation is dependency-injected only
by isolated tests.

Due-message/task reads project scheduling metadata, then point-read only the
selected batch's payloads. Task eligibility and lease filters run in Table,
not after downloading historical Task bodies. A changed ETag between the scan
and point read defers that candidate to a later tick. Worker cadence and
delivery deadlines are unchanged. These non-key filters still perform Table
scans; they reduce transferred payload, not create a secondary index.

Task listing projects status and cursor metadata and hydrates only the returned
page. Legacy rows without status metadata are read once and conditionally
backfilled with an ETag-protected merge; subsequent pages do not read those
bodies for filtering. Existing cursors, total counts, ownership checks and
history/artifact options remain supported. Due-read diagnostics report
candidate count, hydrated count, latency and oldest eligible age at most once
per minute per worker, plus slow reads.

Task submission and query, `SUBMITTED`/`WORKING` progress, terminal
`COMPLETED`/`FAILED`/`CANCELED` state, text Artifacts, paginated listing, and
cooperative cancellation are supported. A working Task becomes `CANCELED` only
after the destination runtime confirms that the matching execution stopped;
otherwise its nonterminal state is returned truthfully. Task execution remains
in the destination runtime; Peer does not run a model. Input-required handling,
push notifications, and streaming are not supported in this phase. A process
loss after runtime admission fails the Task explicitly rather than blindly
re-executing it. This provides durable idempotency and ordered state, not a
claim of exactly-once external actions.

## Configuration

Deploy Central Peer once per environment, replacing all old writers before
the initial backfill (a brief service interruption is acceptable). Startup creates
`<prefix>MessageDue`, streams existing active messages and records a completion
marker before serving traffic or starting workers. An interrupted backfill
replays idempotently at the next startup. Subsequent startups skip the scan.
No mode setting, manual command, or periodic reconciliation is required.
Writers from before this change cannot maintain the index; do not keep them
serving during cutover or reuse a completed marker after rolling back to them.

The indexed tick reads one time-key range in the `active` partition (up to the
worker batch size), then point-reads the authoritative Messages rows. The
original ETag/lease and dedup checks still decide delivery. A pointer moves on
claim/retry and disappears on terminal commit; a failed move leaves a stale
or missing pointer, not a second authority. New admissions acknowledge only
after indexing. If a pointer is
entirely missing and the sender does not retry, the recorded message may never
be delivered. Normally the new table has one row per outstanding message,
not one row per historical delivery. A failed or overlapping move can temporarily
leave extra rows. Task polling is unchanged.

Copy `.env.example` as a reference. App Service should provide these as
environment variables; no `.env` file is required.

| Variable | Meaning |
| --- | --- |
| `PORT` | HTTP port, default `7340` |
| `PEER_PUBLIC_URL` | Public HTTPS service origin used by the agent card |
| `PEER_AAD_TENANT_ID` | Entra tenant ID |
| `PEER_AAD_AUDIENCE` | Required inbound access-token audience |
| `PEER_ALLOWED_RELAY_OIDS` | Comma-separated object IDs of relay managed identities |
| `PEER_ALLOWED_RELAY_ORIGINS` | Comma-separated HTTPS origins permitted as home relays |
| `PEER_RELAY_BINDINGS_B64` | Base64-encoded JSON map from every allowed Relay object ID to its exclusive home Relay origin(s); required for multiple Relays/origins |
| `PEER_LEGACY_RELAY_OIDS` | Optional comma-separated prior owner IDs eligible for origin-bound bot ownership migration |
| `PEER_AAD_JWKS_URI` | Optional JWKS override |
| `PEER_TABLES_ENDPOINT` | Azure Tables account endpoint |
| `PEER_TABLE_PREFIX` | Alphanumeric table prefix |
| `PEER_RELAY_AUDIENCE` | Outbound relay token audience |
| `PEER_MANAGED_IDENTITY_CLIENT_ID` | Optional user-assigned identity client ID |
| `PEER_MAX_ATTEMPTS` | Maximum delivery attempts, default `6` |
| `PEER_BASE_RETRY_MS` | Initial retry delay, default `1000` |
| `PEER_MAX_RETRY_MS` | Retry-delay cap, default `60000` |
| `PEER_MESSAGE_TTL_MS` | Message lifetime, default one day |
| `PEER_WORKER_INTERVAL_MS` | Worker interval, default `1000` |
| `PEER_WORKER_BATCH_SIZE` | Maximum claims per tick, default `25` |
| `PEER_DELIVERY_LEASE_MS` | Claim lease, default `30000` |
| `PEER_MAX_MESSAGE_CHARS` | Serialized A2A Message limit, default `64000` |

Inbound Relay bearer tokens are validated using standard Microsoft Entra RS256
JWT verification (`jose` remote JWKS). Inbound requests reject any token with
`scp`, require `idtyp === 'app'`, non-empty `azp`/`appid`, matching `aud`,
`tid`, and allowlisted relay `oid`.

The identity needs Azure Storage Table Data Contributor on the account. Shared
keys and connection strings are not supported.

## Production preparation

Production should use a dedicated Peer Web App, system-managed identity, storage
account, table prefix, Log Analytics workspace, and Application Insights resource
separate from test environments. `scripts/provision.mjs` is create-only and
requires the exact existing Linux App Service Plan, Relay managed-identity object
IDs, HTTPS origins, and an OID-to-origin binding JSON map. Run it with
`--plan-only` to review the resolved target before creating resources. Deployment
uses `scripts/deploy.mjs` with the same explicit bindings. Neither script chooses
resource names or subscription defaults, and no resources are provisioned by a
build or test.

## Build and test

```powershell
npm install
npm run build
npm test
```

For local startup, authenticate with `az login`, set the environment variables,
then run `npm start`. No Azure resources are provisioned by this package.
