# Twin Peer Service

Central Node 24 service for scope-bound Twin peer discovery and A2A message
routing with durable metadata and temporary in-memory content. It uses Express, A2A Protocol v1.0 JSON-RPC, Microsoft Entra
bearer authentication, and Azure Tables with token credentials. It has no
Service Bus or secret-based authentication.

Deployment resolves the current worktree's exact Git revision and records it
in the package marker and `PEER_BUILD_SHA`, so health/boot evidence identifies
the deployed code rather than retaining a prior deployment's revision.

## API

Public endpoints:

- `GET /healthz` — reports background worker liveness (`workers.retry` and `workers.task`), returning HTTP `200` (`status: "ok"`) when healthy and HTTP `503` (`status: "degraded"`) if either worker is stalled
- `GET /.well-known/agent-card.json`

All other endpoints require a Microsoft Entra app-only bearer token (`idtyp === 'app'`, no `scp`, matching tenant `tid`, audience `PEER_AAD_AUDIENCE`, and allowlisted relay `oid` verified via `jose` remote JWKS):

| Route | Purpose |
|---|---|
| `PUT /v1/bots/:botId` | Register/update a bot's `homeRelayUrl`, `displayName`, optional `iconUrl` / `ownerOid` / initial `acceptPeerMessages` (bound to owning relay OID) |
| `GET` / `PUT /v1/bots/:botId/reception` | Read/write bot-level Peer reception (`{ "enabled": true\|false }`, defaults disabled) |
| `GET` / `PUT /v1/bots/:botId/capability-card` | Read/update owner-declared capability card (version-guarded) |
| `PUT /v1/participation` | Report incremental `{ "botId", "scopeId", "active": true\|false }` membership for an owned bot |
| `GET /v1/peers?botId=...&scopeId=...[&includePresence=true]` | List peer bots participating in the same exact scope; optional `includePresence=true` queries home relays (`POST /peer/directory/bots`) for live WebSocket connection snapshots (`true` / `false` / `null`, omitting confirmed `deprovisioned` bots) |
| `PUT /v1/bots/:botId/scopes/:scopeId/display-name` | Save a Portal-only display-name override for an exact scope |
| `POST /a2a` | A2A v1.0 JSON-RPC `SendMessage`, `GetTask`, paginated `ListTasks`, and `CancelTask` |

### Message and Task transport

- `SendMessageRequest.metadata` requires `twin.peer.senderBotId`, `twin.peer.targetBotId`, and `twin.peer.scopeId` (plus `twin.peer.conversationId` for channel thread routing).
- `Message.messageId` is the durable idempotency key. Standard sends return a `Message` acknowledgement; `configuration.returnImmediately=true` durably creates a tracked `Task` (`SUBMITTED`).
- Workers forward messages/tasks to the target bot's `homeRelayUrl` over A2A v1.0 JSON-RPC using `ManagedIdentityCredential` / `DefaultAzureCredential` (`PEER_RELAY_AUDIENCE`).
- Optional `PEER_SEND_OWNER_OID=true` (default `false`) attaches `twin.peer.senderOwnerOid` from the sender's registration at dispatch time.

## Storage and delivery

- Durable metadata (`<prefix>Bots`, `<prefix>Participation`, `<prefix>Messages`, `<prefix>Tasks`, `<prefix>MessageDue`) is stored in Azure Tables using OAuth-only Entra RBAC (`Storage Table Data Contributor`; no shared keys or connection strings). Message/task content stays in a bounded in-memory cache with TTL (`PEER_MESSAGE_TTL_MS`) and is never written to Azure Table Storage.
- Participation updates incrementally from authenticated Teams messages and installation events (no global historical scan); chat caches refresh every 10 minutes.
- Delivery workers claim work with ETag-protected leases and bounded exponential backoff up to `PEER_MAX_ATTEMPTS`.
- Local embedded tests use `createPeerRuntime` in `src/runtime.ts` with `SqlitePeerStore` (Node 24 built-in SQLite).

## Configuration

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
