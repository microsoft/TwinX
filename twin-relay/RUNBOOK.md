# twin-relay RUNBOOK

Ops manual for the self-hosted TwinX Relay & Portal Web App.

## Common Admin Tasks & Troubleshooting Quick Index

| Need | Jump to |
|---|---|
| Provision a new Relay / logical instance | [First-time provisioning](#first-time-provisioning) · [Logical relay instances and route preparation](#logical-relay-instances-and-route-preparation) |
| Build and deploy Relay | [Deploy](#deploy) |
| Verify Relay health & stream live logs | [Health checks](#health-checks) · [Tail logs](#tail-logs) |
| Grant Portal admin access or inspect Bot registry | [Make someone an admin](#make-someone-an-admin) · [Inspect the registry](#inspect-the-registry) · [Admin Users and Bots views](#admin-users-and-bots-views) |
| Rotate Portal cookie key or add redirect URI | [Rotate the cookie signing key](#rotate-the-cookie-signing-key) · [Add an extra redirect URI (e.g. local dev)](#add-an-extra-redirect-uri-eg-local-dev) |
| Managed bot retirement stopped with Azure `04606` | [Check identity bindings and permissions](#portal-deprovision-stops-with-azure-04606) |
| Portal login `AADSTS50011` reply URL mismatch | [Portal login fails with `AADSTS50011: reply URL does not match`](#portal-login-fails-with-aadsts50011-reply-url-does-not-match) |
| Teams bot "is unable to respond" or `/api/messages` 401 | [After register, Teams says the bot "is unable to respond"](#after-register-teams-says-the-bot-is-unable-to-respond) · [`/api/messages` returns 401 for a known bot](#apimessages-returns-401-for-a-known-bot) |
| Local `twin-main` WebSocket `INVALID_TOKEN` | [Laptop WS connect fails with `INVALID_TOKEN`](#laptop-ws-connect-fails-with-invalid_token) |
| Teams inbound dead after endpoint migration | [Teams inbound dead after an endpoint migration (outbound still works)](#teams-inbound-dead-after-an-endpoint-migration-outbound-still-works) |

## Table of Contents

- **Security, Auth & Browser Protection**
  - [Portal browser response protection](#portal-browser-response-protection)
  - [Cloud Portal request protection](#cloud-portal-request-protection)
  - [Portal link rendering](#portal-link-rendering)
  - [Relay browser-origin policy](#relay-browser-origin-policy)
  - [Native WAM OIDC credentials](#native-wam-oidc-credentials)
  - [Experimental Connector 401 fallback](#experimental-connector-401-fallback)
- **Peer Messaging, Delivery & Stats**
  - [Admin-only Peer traffic controls](#admin-only-peer-traffic-controls)
  - [Ordinary Peer Message delivery expiry](#ordinary-peer-message-delivery-expiry)
  - [Tracked Task result display retries](#tracked-task-result-display-retries)
  - [Per-bot message statistics (hourly operational logs)](#per-bot-message-statistics-hourly-operational-logs)
  - [Delivery adapter contracts](#delivery-adapter-contracts)
- **Provisioning, Deployment & Health**
  - [Resources](#resources)
  - [First-time provisioning](#first-time-provisioning)
    - [Logical relay instances and route preparation](#logical-relay-instances-and-route-preparation)
    - [Bounded creator-only backfill to instance 0](#bounded-creator-only-backfill-to-instance-0)
  - [Deploy](#deploy)
  - [Health checks](#health-checks)
  - [Tail logs](#tail-logs)
- **Common Operations**
  - [Common operations](#common-operations)
    - [Admin Users and Bots views](#admin-users-and-bots-views)
    - [Durable connection history and overlapping workers](#durable-connection-history-and-overlapping-workers)
    - [Make someone an admin](#make-someone-an-admin)
    - [Inspect the registry](#inspect-the-registry)
    - [Registry setting size and format](#registry-setting-size-and-format)
    - [Admin Settings storage](#admin-settings-storage)
    - [Opt-in online/offline notifications](#opt-in-onlineoffline-notifications)
    - [Force a TeamsLayer rebuild](#force-a-teamslayer-rebuild)
    - [Rotate the cookie signing key](#rotate-the-cookie-signing-key)
    - [Add an extra redirect URI (e.g. local dev)](#add-an-extra-redirect-uri-eg-local-dev)
- **Troubleshooting**
  - [Troubleshooting](#troubleshooting)
    - [Portal Deprovision stops with Azure 04606](#portal-deprovision-stops-with-azure-04606)
    - [Portal login fails with `AADSTS50011: reply URL does not match`](#portal-login-fails-with-aadsts50011-reply-url-does-not-match)
    - [After register, Teams says the bot "is unable to respond"](#after-register-teams-says-the-bot-is-unable-to-respond)
    - [`/api/messages` returns 401 for a known bot](#apimessages-returns-401-for-a-known-bot)
    - [Laptop WS connect fails with `INVALID_TOKEN`](#laptop-ws-connect-fails-with-invalid_token)
    - [Historical personal-chat IDs after reinstallation](#historical-personal-chat-ids-after-reinstallation)
    - [Teams inbound dead after an endpoint migration (outbound still works)](#teams-inbound-dead-after-an-endpoint-migration-outbound-still-works)

## Portal browser response protection

`configureRelayHttp` applies `nosniff`, host-scoped HSTS (`max-age=31536000`)
and CSP `frame-ancestors 'self'` to `/portal` responses and the signed-in
product page `/`, before authentication and body parsing.
HSTS is emitted behind TLS-terminating proxies as well;
browsers ignore it on plain HTTP. It does not enable App Service HTTPS-only,
add subdomain/preload policy or change authentication.

Portal-owned dynamic responses default to `private, no-store`; responses
carrying `no-store` are not compressed. Shared static assets retain their
existing cache lifetime and compression. Personalized handbook pages and
owner-gated bot images are not stored.

The local Console runs strictly on `127.0.0.1` loopback on the user's host
machine (no Relay HTTP tunnel or embedded Teams Tab framing).

Portal-owned routes accept only the standard HTTP methods used by the app;
unsupported methods return 405 before authentication. JSON body failures
return generic 400/413 JSON, and unexpected Portal failures retain server-side
logging without returning exception details in pages, job status or redirects.
Validation errors remain actionable. This does not change the separate
native attachment-token forwarding protocol or claim its policy approval.

## Cloud Portal request protection

After session validation, unsafe cloud `/portal` cookie requests require **both**
`Origin` equal to the configured public origin and `Sec-Fetch-Site: same-origin`.
Missing, `null`, cross-site or same-site-only metadata returns 403 before route
side effects. They also require a **session-bound CSRF token**. See the
[OWASP modern-browser and standard-origin guidance](https://cheatsheetseries.owasp.org/cheatsheets/Cross-Site_Request_Forgery_Prevention_Cheat_Sheet.html).
Express 5 supplies no built-in CSRF middleware; bearer verification does
not protect page/form requests.

The token is HMAC-SHA256 of the **exact signed session cookie**, under a separate
`portal-csrf-v1` purpose using the existing cookie signing key. It is not a
per-owner/generation constant, an authentication credential, or a one-use token.
New cookies also contain a random session ID; existing valid generation cookies
obtain their token on ordinary page reload, without re-login or data migration.
Expiry/revocation is enforced by cookie authentication on every operation.

| Transport | How the proof travels |
|---|---|
| Authenticated bootstrap | `GET /portal/auth/csrf` returns `{token}` with `private, no-store`; requires a valid cookie session |
| JSON/fetch, multipart uploads, raw Console requests | `X-Twin-CSRF` header; rejected before Multer, upload processing or tunnel forwarding |
| Native URL-encoded Portal forms | Hidden `_csrf` field (also rendered for no-JS forms), removed before business handlers |

Missing, malformed or another session's proof returns 403 with a generic
reload-and-retry error, before quotas/business side effects. Header takes
precedence over body. Tokens never go in URLs or diagnostic output. Safe
GET/HEAD/OPTIONS do not require a token. Existing narrower form-parser limits
are retained. Multipart registration now uses the existing asynchronous form
flow: JavaScript is required so the header
is checked **before upload middleware parses/buffers files**; no body-only upload fallback.

The shared Portal bootstrap adapts only same-origin `/portal` unsafe fetches
and native forms. It never adds a proof to external, safe or credential-omitting
fetches; token-bearing fetches reject redirects rather than risk forwarding it
to another origin. It does not silently retry mutations. After another sign-in,
an already-open page may need reload to acquire the new session's proof.

Scripts should use the existing verified `Authorization: Bearer` path, without
cookies, rather than synthesize browser metadata/tokens. A valid cookie still takes
precedence over a bearer header. Generation-less legacy cookies remain invalid
and require sign-in. Logout also requires a token, while OIDC state/PKCE
retains its own contract.
After a lost logout acknowledgement, an old signed cookie plus its proof permits
**browser cleanup only**, not another revocation or business operation.
Roles, owner gates and validator selection remain unchanged.

Substituted local test auth factories (`localAuthFactory`) are **not evidence**
for the production token/signature/generation guard; verify production
`buildAuth` behavior with loopback checks and a live test deployment.

Cloud Portal requests are limited per **verified owner OID**, shared across that
owner's cookies, tabs and bearer callers, in independent fixed one-minute windows:

| Bucket | Limit per worker | Scope |
|---|---|---|
| Mutations | 60 | Unsafe methods after authentication/CSRF, including registration, admin, identity, and Network writes |
| Network renders | 20 | `GET`/`HEAD /portal?tab=network`, regardless of filters/environment |

These allow a mutation each second and a Network refresh each three seconds.
Network is not automatic polling: one render can make three Peer reads per
owned bot plus up to 32 directory reads. Safe status/version polling, other
safe reads, static assets, SSE, and auth/protocol routes
are outside these rate buckets. Existing upload concurrency and registration
deduplication/bot caps remain independent.

Rejected requests return 429 with `Retry-After`, `no-store`, an actionable JSON
error or normal HTML error page, and a structured `request rate limited` log.
No action is queued or silently dropped; clients must wait before retrying.
Each bucket holds at most 10,000 owners; new owners at capacity receive 429
until reset, without evicting/resetting existing quotas. Counters clear lazily
at the next request after window expiry and reset on restart. This is **not**
a distributed or rolling-window quota: adjacent windows permit boundary bursts,
and N workers/instances can admit N times the rate. It is not an anonymous
edge/DDoS limit or a distributed quota.

## Portal link rendering

Generated Network external links include `noopener noreferrer`. Platform URL
parsing provides canonical host/IDN handling; browser hover still exposes the
full href.

## Relay browser-origin policy

Socket.IO uses its default CORS behavior: cross-origin HTTP polling and
preflight responses do not grant browser access with `Access-Control-Allow-Origin`.
No wildcard grant or browser-origin allowlist is configured.

Main's native WebSocket transport does not depend on CORS. This is not a
WebSocket connection denylist: `/twin` still authenticates tokens and checks
bot ownership and effective policy. Origin is not an authorization credential.
Portal same-origin APIs, Teams framing and localhost Console behavior are unchanged.

## Native WAM OIDC credentials

`TWIN_WAM_OIDC_ENABLED=true` enables the additive `/twin` handshake credential
`auth.tokenType=wam-session`. It defaults off. Existing Azure CLI access tokens still
require `twin.connect`; no token-type field is needed by old clients.

`POST /api/auth/wam/login` exchanges a valid Entra ID token and matching
Microsoft UserInfo access token for a bot-scoped Relay session.
`POST /api/auth/wam/renew` validates the existing signed login and fresh UserInfo
identity, not the old ID token. Microsoft access tokens remain opaque and are
sent only to the validated Microsoft discovery/UserInfo endpoints.

Each connection session lasts 15 minutes. An eight-hour login boundary is never
extended by renewal. The Relay closes the transport when the session expires,
allowing the client to renew and reconnect. Ownership, availability and current
validator policy are checked at login, renewal and handshake; existing policy
rechecks also apply. No one-time nonce gate is added. A session alone cannot renew.

Session signing uses a purpose-separated key derived from the existing Portal
cookie key. With the default process-local key, Relay restart invalidates sessions.
Do not change signing-key configuration as incidental verification.

`TWIN_WAM_OIDC_ENABLED` is a deployment setting: restart is needed to apply changes.
Health and boot logs expose its value. Older relays do not expose the session endpoints.

Deploy the compatible relay before using native OIDC clients. Confirm the flag
in `/api/health` and exercise both credential types against the selected TEST
instance. Preserve Portal Web callbacks and existing localhost registrations
until old clients migrate.

## Experimental Connector 401 fallback

**Portal > Admin > Settings > Connector 401 fallback** enables fallback for
every bot on the selected relay instance. It defaults off. **Save** persists
the setting in the instance's `adminsettings` table (local development: adjacent
`admin-settings.json`), with the existing admin authorization, CSRF checks and
revision guard. Older clients that omit the field preserve its saved value.
The earlier `TWIN_CONNECTOR_FALLBACK_ENABLED` environment switch is no longer
read; after upgrading an experimental installation, enable it in the Portal.

Changes apply without a restart, including existing Connector clients and
other workers: the durable value is checked before a cached route, after the
initial 401 and before each subsequent fallback attempt, without a
settings-cache delay. Healthy uncached requests do not read the setting.
A settings-read failure logs a warning and
stops fallback rather than reusing a cached enabled value. Turning it off does
not cancel an HTTP request already in flight. Boot logs and `/api/health`
expose `connectorFallbackEnabled`.

After a single Connector HTTP request explicitly returns 401, retry the same
serialized request against the remaining endpoint combinations, once each:
`pilot1.botapi.skype.com/amer`, `smba.trafficmanager.net/apac`, then
`smba.trafficmanager.net/amer`, skipping the original combination. Pilot1 is
first because all observed natural production fallback successes through
2026-10-27 09:32 UTC+08 used that endpoint. `smba/emea` remains excluded from
fallback targets. An incoming EMEA URL remains a
valid original destination; after its 401, all three alternatives are eligible.
Other supported originals have at most two alternatives.

A successful fallback (HTTP 2xx) stores the complete original request URL to
successful URL mapping in this relay process's memory, keyed by bot ID and
configured tenant as well as the full URL. It is shared across that bot's
Connector clients, not across bots or worker processes. Paths, activity IDs
and query strings remain part of the key; this is not a host-wide routing rule.
The fixed lifetime is five minutes from learning, and cache hits do not extend
it. Expired entries are removed on lookup and pruned when learning a new route.
No database or saved conversation reference is changed.

While the admin gate is enabled, a live mapping goes directly to the cached
URL, skipping the original request. Only a cached HTTP 401 invalidates it and
restarts the original-request/normal-fallback sequence. That sequence can try
the previously cached endpoint again; it does not recursively re-enter the
cache. Original success ends the request without learning a mapping. Any new
successful fallback is cached for a fresh five minutes. Other HTTP errors,
timeouts and network failures keep their existing handling: they neither
invalidate a live mapping nor initiate this restart sequence. Disabling the
admin gate bypasses cached routes too, and streams always use the original.

The tenant, conversation, activity, body, and bearer token remain unchanged.
Only HTTPS URLs for the observed original host/region pairs and the configured
tenant's `/v3/conversations/` API are eligible. Arbitrary hosts, sovereign
endpoints, global `/teams/` URLs, and streaming bodies are not retried.

The hook is below the SDK error interceptor and covers inbound replies,
continuations, Peer result display, notifications, reactions, and member reads.
It never replays the whole turn or changes stored conversation references.
Fallback has a 15-second aggregate budget and disables redirects. Stop on the
first non-401 response, transport error, cancellation, or deadline; timeouts and
403/429/5xx do not initiate fallback. Exhaustion preserves the caller's original
rejected-versus-resolved HTTP error handling.

`[connector-fallback]` logs identify the bot, conversation, request, candidate
URL, status, duration, upstream request ID when available, and successful
message ID. They do not log tokens or message contents.
`cache-hit`, `cache-result`, `cache-failed`, `cache-invalidated`, `cache-expired`
and `cache-stored` events distinguish route reuse from a newly triggered 401
retry; a successful cache hit is not a new 401 recovery.
This is experimental
cross-endpoint/region routing, not a confirmed fix for Connector authorization.
Do not enable it in production without explicit rollout authorization.

## Admin-only Peer traffic controls

On the bot's home relay, **Admin > Bots > Peer** has independent **Send** and
**Receive** switches. They are not rendered on owner pages, included in client
bundles, or published to the Peer directory. Only current portal admins may POST
`/portal/admin/bots/:botAppId/peer/send` or `/peer/receive` with `enabled=on|off`
and the bot's current `revision`. Normal portal CSRF protection and registry
revision checks apply; a stale page returns 409 rather than overwriting policy.

Both gates default to **on**, including legacy records, preserving existing
behavior. **Off is a hard veto**, checked before global message policy and owner
reception preferences. On does not grant membership or override any other
restriction. Owner reception changes, automatic Network enrollment and bot
availability changes never modify these admin gates.

The relay reads only the current bot's durable policy at traffic boundaries and
fails closed when that read fails. Azure uses a point lookup selecting the bot
ID, owner OID/UPN, lifecycle status and two Peer gates; it does not list all bots,
fetch icons or reload the registry cache. Local JSON mode selects that bot's
policy from its existing registry file. Send covers explicit messages, committed Teams mention
forwarding, Task submissions, runtime Task updates and result display/recovery.
Receive covers Peer message/Task admission and pending runtime delivery,
including reconnects and retries. Task query/cancel exchanges require both
directions, preventing result retrieval from bypassing a disabled gate.
Metadata observation and discovery remain available. Pending durable work is
retained, with ordinary Messages subject to the delivery expiry below; already
admitted work is not canceled or retracted. Ordinary Teams posts are unaffected:
a committed mention may already be visible in Teams when its separate Peer
forwarding is blocked.

Structured logs use `peer.admin-policy.changed` for saves/rejections (actor,
bot, direction, old/new value on success), `peer.admin-policy.blocked` for
vetoes (bot, direction, operation and available message/request/task/scope IDs),
and `peer.admin-policy.unavailable` for failed policy reads. Caller errors do
not disclose the admin switch values. Global-gate blocks use
`peer.global-policy.blocked`. No message bodies are logged by these checks.

Peer reception also requires the bot owner to match the current **Network user
allowlist** (UPN, OID or domain wildcard). The relay reads `network_users` from
the existing registry backend at each receive-policy check, rather than relying
on the startup cache or pushing changes to clients. Removing the owner's last
matching entry makes effective reception false and blocks new admission and
queued/retry delivery without reconnecting the client. Read failures fail closed.
The saved owner reception preference is not overwritten; re-adding the owner
restores that preference, including an explicit OFF. Admin OFF still wins first.
Logs identify `peer.reception.allowlist.blocked` / `.unavailable`.

## Ordinary Peer Message delivery expiry

Peer message and tracked-Task tables retain their existing names, keys and
fields, but new writes contain no message/input/result bodies. `messageJson`,
`text`, `inputMessageJson`, `inputText` and central `payloadJson` are empty.
Acknowledgements retain their envelope without parts. `taskJson` retains the
Task envelope, routing metadata and status, without history, Artifacts or status
messages. Central attempt/error fields retain fixed error codes, not exception
text. Bot registration, participation, cards and policy storage are unchanged.

Bodies are process-local: each Table store has a 16 MiB / 1,000-entry budget,
including reservations for concurrent writes. Capacity rejects admission or
updates explicitly; it does not evict another task's body. Inbox content expires
after 15 minutes or is released after client admission. Active Task content has
a 24-hour memory lifetime; terminal content is retained for 15 minutes after its
state write. Reads and duplicate submissions never refill or extend that cache.
These are content-retention limits, not new execution/cancellation guarantees.

After process loss, IDs, ownership, deduplication and last known states remain.
Within one process, body reads wait for in-flight writes for the same key to
settle and publish their committed content; other keys are independent. This
closes the gap between Table commit visibility and its write response without
adding distributed coordination. Failed writes never publish their candidate
body, and an older pending response cannot revive content after newer expiry.
Missing input is never automatically replayed or admitted as an empty request;
tracking may fail with `CONTENT_UNAVAILABLE`. A known execution ID can still be
polled, and a working destination Task can still be probed or canceled through
its existing metadata. Completed Tasks can be queried without Artifacts after
content loss. Main reports that their full result is unavailable. Result-display
receipts stay durable; lost result text is not treated as a successful display.

Deploy upgraded Peer and home Relays together before claiming this policy for
the whole path; old writers still persist content. Table schemas require no
migration. Existing rows are readable, but new full-row writes strip old body
fields. This does not purge untouched historical rows, backups, Teams posts or
Main/Copilot history. Do not roll back to an old writer expecting empty-body
records to regain content; pause traffic during a mixed-version cutover.
No historical-data cleanup or production activation is performed by this change.

The destination relay will not start a new laptop delivery at or after
15 minutes from the original persisted `receivedAtMs`; duplicates never reset
this clock. Recovery queries filter `receivedAtMs > now - 15 minutes` in Azure
Table, so expired bodies are not returned or individually logged. This reduces
transfer/processing, not the storage's internal partition scan.

Initial/retry delivery also checks the deadline, including after asynchronous
policy reads. Expiry clears its retry timer and logs `peer.runtime.delivery.expired`
with message/routing IDs and age, without emitting or recording success.
There is no new status field, expiry write, index or durable cleanup job.
Original metadata rows/receipts remain for deduplication. A delivery started within
the window may acknowledge later; Task and LLM scheduling behavior is unchanged.

## Tracked Task result display retries

Automatic Teams result display stops 15 minutes after the Task's persisted
completion time (`updatedAtMs`). Reconnects, relay restarts and duplicate
completion updates do not extend this window. Expiry clears pending recovery
timers and logs `peer.task.teams-display.expired`; it does not mark the display
as successful or change the completed Task or its artifacts. The requester can
still retrieve the full report through the existing Task query. Runtime
admission and working-Task recovery are unchanged.

## Per-bot message statistics (hourly operational logs)

The relay tracks approximate per-bot message counters in process memory split
into `teams` / `peer` and `sent` / `received`. Hours are UTC calendar windows
`[start, end)`. The first hour can be partial. No Portal JSON endpoint, owner
UI, or database is exposed for these counters. Adapter rebuilds and laptop
reconnects do not reset in-memory counters; an abrupt restart clears memory,
including any not-yet-logged partial hour.

Counting boundaries:

- `teams.received`: authenticated Teams `message` activities reaching the bot's
  adapter, including commands and messages subsequently buffered or answered by
  the relay. Other activity types are excluded.
- `teams.sent`: new Teams `message` activities with a returned message ID,
  including cards, offline/presence notifications, private command replies and
  Peer display copies. Edits, deletes, reactions, typing, failed/empty sends do
  not increment the count. A new Wiki review/recovery card and its public reminder
  count as two sent messages. An update to the same card does not change these
  counts.
- `peer.sent`: each successful Peer acknowledgement. A multi-recipient message
  counts once per recipient; successful retries can increment it again.
- `peer.received`: a newly accepted durable destination inbox entry, not an
  inbox duplicate or a later delivery/retry to the laptop. This is not a count
  of completed model turns. Tracked Tasks, status/cancel RPCs, discovery and
  blocked/failed sends are excluded.

The Teams and Peer numbers describe **different transports**: a Peer mention
can create one Teams display and several Peer deliveries. Do not sum them as
unique user messages. Counts are approximate: the statistics module retains no
message IDs or bodies, and repeated deliveries/successful retries may count again.
The existing destination-inbox duplicate check is unchanged. Memory use depends
on bots and populated hourly windows, not the number of individual messages.

At each UTC hour boundary, `relay.messages.hourly` prints **one short line per
bot with traffic in the completed hour**, carrying the masked bot ID prefix
(`8 chars + ***`), hour start, and four counters (stdout logging strips
plaintext `upn`/`email` and masks user OIDs, bot IDs, conversation/channel IDs,
and message IDs to an 8-character prefix plus `***`). Quiet bots and empty hours print nothing; a delayed timer catches
up populated windows without repeating already logged hours. Maximum volume is
24 lines/day per continuously active bot (100 active bots: 2,400 lines/day).
An abrupt restart clears memory, including any not-yet-logged partial hour.

## Resources

| What | Description |
|---|---|
| Subscription | Target Azure subscription hosting the Relay and per-user bots |
| Tenant | Single Microsoft Entra tenant for Relay and Portal sign-in |
| Resource group | Dedicated Resource Group for the Relay Web App, Plan, and storage |
| App Service Plan | Linux App Service Plan hosting the Relay Web App |
| Web App | `<your-relay>` → `https://<your-relay>.azurewebsites.net` |
| Portal UAMI | User-Assigned Managed Identity with Contributor on the bot Resource Group |
| AAD app reg | Entra app registration for `/twin` WS and Portal OIDC sign-in (one per environment) |
| Per-user UAMIs | `twin-<user>-<rand>-id` (created by portal at register time) |
| Per-user bots | `twin-<user>-<rand>-bot` (created by portal at register time) |
| Registry | Azure Table Storage table `registry`; production uses the Web App system-assigned identity with `Storage Table Data Contributor` |
| Admin settings | Azure Table Storage table `adminsettings`, singleton `PartitionKey=portal`, `RowKey=settings`; same identity/RBAC |
| Conversation references | Azure Table `conversationrefs`, keyed by `(botAppId, conversationId)` |

## First-time provisioning

### Logical relay instances and route preparation

`TWIN_INSTANCE_ID` is a logical storage namespace, not an App Service worker ID.
Unset/empty/`0` preserves existing names, including a custom `TWIN_TABLE_NAME`.
A canonical positive integer appends `I<id>`: `registryI1`, `adminsettingsI1`,
`conversationrefsI1`. Final names must satisfy Azure's 3–63-character table rules.
`userroutes`, `userbypass` and `routeconfig` are shared across instances and never suffixed.
Keep `TWIN_TABLE_NAME` set to the **base**, not the already-suffixed name.
Provisioning new nonzero instances requires an explicit new service UAMI name;
compatible plans and the shared portal app can be reused without resizing the
plan or changing existing callbacks/FICs.

Use `prepare-instance-routing.mjs --catalog-only` to add an instance without
reading/backfilling legacy users. It stages absent catalog/settings rows only,
preserves current settings and surfaces conflicting existing catalog values.
It creates an absent initial settings row disabled/default0. Apply the requested
final settings through the selected site's Admin API. Passing `--apply` writes
to Azure Table Storage; always preview with `--dry-run` first.

Nonzero instances require the Table backend and **independent, initially empty
data directories**. Never copy instance-zero `/home/data` or local JSON files
into a new instance. Registry/settings and conversation-reference legacy imports
are disabled for nonzero IDs. Bots, users, settings, icons and conversation
references remain instance-local.

After `npm run build` in `twin-relay`, the following preparation command is
**read-only by default** (including table creation). Every target is explicit;
replace the placeholders, sign in through `az login` with the specified tenant
and operator, and review the JSON counts/conflicts:

```pwsh
node .\scripts\prepare-instance-routing.mjs `
  --table-endpoint https://<account>.table.core.windows.net `
  --tenant-id <tenant-uuid> --admin-oid <signed-in-admin-oid> `
  --instance-id 1 --base-url https://<instance-1-host> `
  --legacy-table <existing-instance-zero-registry-table> `
  --known-instance 0=https://<instance-zero-host> --dry-run
```

Repeat `--known-instance ID=https://host` for other known instances. The legacy
table must belong to the explicitly supplied tenant (old registry rows have no
tenant column); the script cannot infer or verify that association. The admin
OID must match the signed-in operator; preparation does not add bypass entries.
AAD Storage Table Data Reader suffices for dry-run; apply requires Contributor.

Only after authorization/review, replace `--dry-run` with `--apply`. The script
ensures the selected instance's three tables plus the shared routing tables,
inserts a missing disabled/default-`0` settings row, inserts missing catalog
rows, and insert-only backfills instance-`0` routes for legacy users
(normalized OIDs, source `init`, ISO timestamp).
Existing settings and their ETags are preserved, **even if routing is enabled**;
updates belong to the ETag-protected admin API. Route/bootstrap inserts use `createEntity`
(compare against absence), never upsert/replace. Known legacy user metadata
may add UPN aliases and ETag-merge readable names/UPNs without changing destinations.
Preflight conflicts cause no
writes; a concurrent conflict stops remaining inserts without undoing previous
successful inserts. Exit `2` means conflicts need review;
exit `1` means validation/auth/storage failure. No routing is enabled by this
script, and no users, bots, or reference rows are copied between instances.

This is an initial-deployment backfill, not a recurring reconciliation job.
After cutover, sign-ins can leave local Users rows on multiple instances.
Do not rerun the legacy-user backfill to classify these new login rows:
it would assign missing routes to instance `0`, rather than the current default.

### Bounded creator-only backfill to instance 0

Use `--creators-only`, **not the broad legacy-user preparation above**, to add
missing instance-0 routes for an existing, explicit creator allowlist. It requires
already-enabled/default-0 routing and an existing matching instance-0 catalog.
It is mutually exclusive with `--catalog-only`; it never creates tables or writes
settings, catalogs, bypasses, users, or bots.

After `npm run build` in `twin-relay` (the script imports runtime `dist` helpers):

```bash
node scripts/prepare-instance-routing.mjs --creators-only \
  --table-endpoint https://<account>.table.core.windows.net \
  --tenant-id <tenant-uuid> --admin-oid <signed-in-admin-oid> \
  --instance-id 0 --base-url https://<instance-zero-host> \
  --legacy-table <existing-instance-zero-registry-table> \
  --exclude-user-oid <excluded-user-oid> --dry-run
```

The exclusion above preserves the owner's existing route, including instance 1,
without rewriting its key, metadata or ETag. Repeat `--exclude-user-oid` only for
explicitly authorized additional exclusions. Any other matched nonzero route or
ambiguous identity blocks **all** planned writes. Exclusions do not authorize
changing destinations. The operator tenant/OID is verified against `az login`
using the same Azure CLI credential flow as legacy preparation.

Only `setting/allowed_creators` in the selected registry supplies membership.
Empty/missing/invalid lists and any wildcard fail closed. Registry `user` rows
provide exact UPN/OID identity mapping only: no display-name matching, implicit
admins or bot owners. Duplicate local OIDs and ambiguous emails fail closed.
OID/email overlap is deduplicated. Unmatched emails become unbound UPN rules
without invented names/users; unmatched valid OIDs become OID-only rules.

Every tenant `userroutes` row is inspected, including UPN aliases, old UPNs,
verified bindings and deletion tombstones. Existing zero routes are skipped;
identity-only bindings and tombstones are preserved rather than resurrected.
New canonical routes and aliases use one atomic, same-partition **create-only**
transaction; manual UPN/OID-only routes also use create-only transactions.
There is no enrichment, binding claim, upsert, rollback, or destination update.

Review aggregate JSON counts (`normalizedEntries`, `duplicateEntries`,
`distinctCandidates`, `matchedKnownUsers`, `preassignable`, `pending`, `same0`,
`excluded`, `tombstones`, `preservedBindings`, `planned`, `plannedRows`).
`planned`/`inserted` count identities; their `Rows` counterparts include aliases.
Counts are derived from current inputs, never a hardcoded expected population.
After explicit authorization, replace `--dry-run` with `--apply`.
Immediately before writes the script re-reads and compares the creator value/ETag,
config revision/catalog, local users and complete tenant route snapshot; changes
abort the plan. Keep creator/config edits and identity-changing route writers
quiescent during application: Azure cannot atomically snapshot multiple tables
or guard absent secondary keys that another writer introduces after preflight.
An insert race stops remaining transactions and reports confirmed partial counts,
without overwriting the winner. Unexpected storage failures fail with partial
counts (a transport-failed transaction may have an unknown outcome).
Rerun dry-run afterward to inspect the natural remaining delta. No relay restart
or deploy is needed for this script-only mode once runtime helpers are built.

For the first deployment that introduces `userbypass`, pause routing-admin edits
while preparation copies legacy bypass entries and all relays are updated.
The old entries are retained for compatibility; removal markers in `userbypass`
prevent them from reappearing. Old binaries do not understand the new bypass
table, so do not resume edits on an old binary during this transition.

Every portal exposes `/portal/admin/routing` to its existing administrators.
Keep the `TWIN_ADMINS` baseline consistent across instances; DB administrators
remain instance-local. Routing is a tab in the Admin area with compact settings
and two independent tables: user destinations and bypass. A user can appear in
both. Admins can add sign-in email (UPN) and name manually, or select a user from
the current instance's Users list. A manual entry is an administrative rule,
not a new account or proof of identity.

Destination edits use the row ETag and apply to subsequent routed page visits.
Automatic default assignment is still insert-if-absent and never replaces an
admin edit. Adding or removing bypass never changes a destination and requires
no route entry. Normal admin/bypass page visits skip routing; `forceRouting=true`
uses the user's destination, assigning the default only when no route exists.
None of these actions changes user roles, creator permissions or owner checks.

User routes also support conditional deletion. It clears the destination, not
bypass or identity bindings; the next eligible routed page visit uses the current
default. Admins and bypassed users still skip allocation unless explicitly
testing routing. The Routing settings test row opens the selected instance in
a new tab with `forceRouting=true`; that instance selection does not override
or save the user's destination. New route dialogs start with the configured
default, while Edit uses the existing route's destination.

UPNs are trimmed/lowercased. Manual email rules bind to the verified tenant/OID
on the first routed page visit before default allocation. Legacy OID records remain readable;
renames and duplicate identity bindings are checked rather than reallocating
the user. Email indexes resolve the current destination, not a stale copy.
Names are display metadata only. Use the sign-in UPN, not an unrelated mail
alias or creator-domain wildcard.

The header's Admin entry opens the configured-instance chooser. Current and
default instances are marked; links enter the selected instance's Admin area
without forcing routing. The catalog remains read-only because deployment
preparation registers instances; it is not an Azure platform limitation.

`/portal?forceRouting=true` explicitly applies normal user routing to the
current account even when it is an admin or bypassed user. Routing must still
be globally enabled. Existing destinations are preserved; an unassigned forced user
receives the normal default atomically. The flag follows only the deliberate
login/cross-instance return chain, not a cookie or ordinary Admin navigation.
Removing it restores the usual exemptions. It never changes authorization,
CSRF, creator permissions or bot ownership. The flag has no routing effect on
POSTs or JSON APIs.

Routing is page-navigation convenience, not API placement enforcement. Explicit
browser page GET handlers route after authentication: portal/register/bot detail,
Admin, guides, troubleshooting, and preview.
Mixed HTML/JSON handlers route only their HTML branch. Polling/SSE, icons,
downloads and all operations remain on the requested site,
with their original session, CSRF, creator, admin and owner checks. An authorized
direct register POST can create locally without allocating a user route; a POST
from an already-open tab also stays local after a destination edit.

Login completes on the visited site before the destination page checks routing.
Local Users records may therefore exist on multiple instances. OAuth/Teams
protocol endpoints never route.
Directory failures stop routed pages, not unrelated APIs. Bot Framework,
WebSocket, and health endpoints remain outside routing.

During initial cutover, finish the legacy backfill before selecting a new
default. Admin sign-in alone does not exercise routing; use a page visit with
`forceRouting=true`. Changing the default never rewrites existing user routes.

```bash
node twin-relay/scripts/provision-external.mjs \
  --tenant-id <tenant-id> \
  --subscription-id <subscription-id> \
  --region <azure-region> \
  --resource-group <resource-group> \
  --web-app-name <your-relay> \
  --admins <admin@contoso.example> \
  --plan-only
```

Remove `--plan-only` to run live provisioning. This is idempotent. It:

- Creates the RG, UAMI, ASP, Web App
- Grants `<web-app-name>-portal-id` Contributor on the RG
- Adds `https://<your-relay>.azurewebsites.net/portal/auth/callback`
  to the shared app reg's Web redirect URIs
- Sets all `TWIN_*` app settings

## Deploy

The relay is bundled into a single ESM file with esbuild (`npm run bundle`),
so the deploy artifact ships **no node_modules**.

```bash
node scripts/deploy-external.mjs \
  --tenant-id <tenant-id> --subscription-id <subscription-id> \
  --resource-group <rg> --web-app-name <your-relay> \
  --storage-account <package-storage> --plan-only
```

Builds (esbuild bundle), zips, then uploads to Blob via Entra RBAC and sets
`WEBSITE_RUN_FROM_PACKAGE`. A failed bundle aborts before staging or publishing.
The script sets the startup command and waits for `/api/health` to report a
fresh worker with the unique deployment ID embedded in the package.

Before packaging, deploy reads the target's `TWIN_TABLE_ENDPOINT`, creates the
fixed `adminsettings` and `conversationrefs` tables with AAD
(`--auth-mode login`), and verifies the Web App system identity's
`Storage Table Data Contributor` role.

## Health checks

```bash
curl -sS https://<your-relay>.azurewebsites.net/api/health
curl -sS https://<your-relay>.azurewebsites.net/api/twin/relay-stats
```

`/api/health` returns HTTP 200 with deployment markers (`buildSha`, `builtAt`,
`deploymentId`) and `authValidator: "jose"`.

## Tail logs

```bash
az webapp log tail -g <resource-group> -n <web-app-name>
```

Useful filters:

- `[inbound]` — Teams → relay
- `[outbound]` — relay → Teams
- `[ws]` — laptop sockets
- `[portal]` — registration / deprovision flows
- `[adapter] onTurnError` — Bot Framework errors

## Common operations

### Admin Users and Bots views

The Users view merges bot owners, recorded portal sign-ins, and explicit
admin/creator entries. By default it shows only identities that have an actual
UsersRepo sign-in record (`hasSignIn`), not an inferred timestamp/count or bot
ownership. Uncheck **Signed-in users only** and Apply to show the full union;
wildcard configuration patterns appear separately only in that full view.
This changes display filtering only, never roles, allowlists, or authentication.

Header filters support Role on Users and Version, Registry status, and
Connection on Bots. Owner lookup still uses the existing search box. Select
checkbox values then Apply: OR within a column, AND across columns/search.
No selection means all values. Choices come from the full filtered scope
before pagination, excluding that column's own filter; selected zero-result
values remain clearable. Unknown version means no reported client version;
an offline bot retains its last reported version. Filter/search/sort/paging
state is carried in the URL. Clearing filters preserves the chosen sign-in scope.

Bot timestamps, Last sign-in, and presence history use browser-local time with
the event date's UTC offset (including DST). Date-only columns and relative
ages remain unchanged; system notifications still show explicit UTC+0.

### Durable connection history and overlapping workers

The existing Registry `presence` row also stores the authenticated socket's
`connectionId`, `lastConnectedAt`, `lastSeenAt`, last reported `machineName`
and `agentVersion`. These are history, not a restored live connection. The
Bot List's online duration still uses the current socket's in-memory
`connectedSince`; restarting/reconnecting starts a new duration. Offline
bots retain historical timestamps and hosting information across relay boots.
Existing Portal layout and online duration rendering are unchanged. Historical
last-seen and machine information populate their existing displays; no new
last-connected detail row or list subline is added. Missing legacy history
remains unknown until the next successfully recorded connection.

Registration uses a point read and an ETag-conditional update (or create).
It runs asynchronously after normal authentication and socket setup, never
delaying or closing the chat connection. There is one registration attempt per
socket; failure/conflict logs an error and pauses that socket's notifications
and checkpoints until a real reconnect. Do not retry registration against a
newer revision and accidentally reclaim another connection's ownership.
The current local socket is checked after the read and after the write,
and again before a completion can enable notifications; a late result cannot
replace a newer socket's metadata or reset its uptime. Checkpoints, presence
transitions and sends use the caller's own socket ID. Old workers cannot adopt
the shared row's newer ID or retry an old update with unconditional Replace.
The conditional state write precedes the idempotent history append; `eventId`
allows an interrupted append to resume within the same process. Both
notification eligibility and the final pre-send step re-read shared ownership.

Engine.IO heartbeats update last-seen in memory and checkpoint at most once
per minute per connected bot, without another per-bot timer. Disconnect
checkpoints preserve the last actual observation rather than the time a
delayed disconnect callback ran. Restored baselines supply history and the last
confirmed state, never notification authority: this worker must observe a
registered local connection and its disconnect before announcing offline.
There is no timeout-based inference about sockets on another worker. Actual
local disconnects retain the 60-second debounce; online confirmation remains
ten seconds, with the existing five-minute boot grace.
Point reads and conditional writes have five-second deadlines. Storage errors
are logged and do not authorize a notification. A checkpoint happens on the
first heartbeat after the minute threshold (normally within 85 seconds);
abrupt loss preserves that last successful checkpoint, older if storage was down.

Local JSON uses synchronous compare/write within one process; it is not a
multi-process store. Azure Table is the cross-worker implementation. The
Table write and Teams POST are not one transaction: a send already in flight
cannot be recalled when ownership changes.
This is best-effort notification, not an outbox: abrupt relay failure can miss
a history event or notice, and startup does not replay or infer downtime.
Fencing requires the new connection to register successfully; if only that
write fails, another worker cannot know it has been replaced. Chat availability
takes precedence over guaranteeing zero misleading notices during storage faults.

**First rollout / rollback:** older binaries still unconditionally replace
presence rows and do not check connection ownership. Do not treat overlap with
those binaries as fenced. Confirm old-version workers have stopped, then
reconnect test clients and verify the row metadata before acceptance. Rolling
back to that writer loses the new metadata on its next state change. New-version
workers may overlap without resetting live uptime or resurrecting a tunnel.

### Make someone an admin

```bash
# Entries can be: alice@contoso.com, *@contoso.com, or a raw OID.
current=$(az webapp config appsettings list -g <resource-group> -n <web-app-name> --query "[?name=='TWIN_ADMINS'].value | [0]" -o tsv)
az webapp config appsettings set -g <resource-group> -n <web-app-name> --settings "TWIN_ADMINS=${current:+$current,}$NEW_ENTRY"
# Web App auto-restarts on appsetting change; admin grant is live after restart (~30-60s).
```

### Inspect the registry

```bash
# Read the Azure Table configured on the Web App. Requires `az login` and
# data-plane access; Azure Table partitions bot records under PartitionKey=bot.
az webapp config appsettings list -g <resource-group> -n <web-app-name> -o table
az storage entity query --account-name <storage-account> --table-name registry --auth-mode login \
  --filter "PartitionKey eq 'bot'" --select ownerUpn botAppId status createdAt -o table
```

The registry backend is Azure Table in production (`TWIN_REGISTRY_BACKEND=table`).
The local JSON backend is used only for local development and as the one-time
migration source; it is not the production system of record.

### Registry setting size and format

All registry `setting` rows (including `allowed_creators`, `admin_list`, and
`network_users`) keep JSON string arrays in one entity. Up to **32,768 UTF-16
bytes** of serialized JSON uses the legacy `value` property with no marker.
Larger writes use numeric `formatVersion=2`, numeric `chunkCount`, and
`value0` through `value{chunkCount-1}`, each at most 32,768 UTF-16 bytes without
splitting surrogate pairs. Each save is one `Replace`, so shrinking removes
old chunks and small lists return to legacy format.

Writes reject entities above a conservative 1 MiB budget (UTF-16 keys, property
names/values, 128 bytes per property, and a 16 KiB metadata reserve), or 252
custom properties; nothing is truncated. Missing rows and legacy reads retain
their previous behavior. Invalid/unknown versioned rows throw rather than
loading a partial list. Creator/admin initialization fails on such errors;
Network eligibility retains its existing logged, fail-closed unavailable mode.
The local JSON backend is unchanged.

**Deploy readers before writing large lists. Old relay code cannot read v2
rows.** Do not roll back to an old reader while any settings remain chunked;
use the supported portal operations with the new reader to reduce each affected
list to legacy size first, or keep the new reader. This is not a concurrency
or cache-coherency fix; do not edit Table Storage directly.

### Admin Settings storage

`adminsettings` is one ETag-protected row (`PartitionKey=portal`,
`RowKey=settings`) containing `botOfflineAutoReply`, `presenceNotificationsEnabled`,
Peer settings, and CSP configuration. Provisioning and deploy ensure the table
using AAD RBAC only. Admin Settings updates fail explicitly on storage errors,
while offline replies use the worker's last valid cached value.

`BotsRepo.reload()` defaults to `force`: every call starts and awaits a new
full-registry read, even when another read is in flight. The Admin Bots list,
management writes, and identity operations retain this behavior. Socket
handshake checks before/after token validation, ordinary laptop operations,
Teams inbound (including private commands and their result-time recheck), and
presence notification bot-gate checks explicitly use `reload('delay')`. These
callers accept a 30-second bot-policy/cache window, shared by all bots using
that repository in one relay process, not across workers or logical relay
instances.

Delayed callers skip a read while a successfully loaded snapshot is under
30 seconds old; when expired, they await one shared in-flight refresh rather
than proceeding on stale data. Snapshot age starts when the successful read
began, so read latency does not extend its lifetime. Startup and successful
forced reads also refresh this timestamp; individual bot writes and projected
policy reads do not. Failures propagate without renewing the timestamp or
falling back to the expired cache. An older read cannot overwrite a newer
completed refresh. This limits delay-triggered scans under healthy storage
to roughly two per minute per repository; force calls and failed-read retries
are additional. There is no background refresh timer.

Each actual full-registry read emits one `[bots-repo] reload` info log at
start, with `phase=start`, `mode`, `backend`, `processId` and a per-repository
`sequence`. Cache hits and callers joining an in-flight read emit no reload
log. Count these events by process/backend and mode to track scan attempts,
including failed or still-pending reads; they are not success notifications.
The main and presence repositories have independent sequences and cache windows
even in the same process/backend, so combined intervals can be below 30 seconds.
The existing `[bots-repo] loaded` event remains a separate startup summary.

Bot `status=active|disabled` remains the owner's availability setting;
`pending`, `deprovisioning`, and `deprovisioned` retain their lifecycle
meanings. The availability override is `adminEnabled=true|false|null`, where null
or absent inherits status. Admin true enables an owner-disabled bot; admin
false disables an owner-active bot. Owner changes and admin overrides use the
bot row's ETag. Once the cached policy shows disabled, message activities are
replied to directly and never buffered or forwarded. Management writes still
update the local cache and kick affected local sockets; other workers can
continue using the prior policy within the accepted cache window. This also
applies to private command execution/results; result-time owner, enabled and
current-socket checks remain in place, but the bot snapshot can be cached.
An expired-cache read must complete before the next action, and an in-flight
operation is not cancelled merely because its initial snapshot expires.
Deprovisioning removes the bot from the local Teams adapter set immediately.
A failed refresh blocks the action but does not disconnect an otherwise
healthy legacy socket.

### Opt-in online/offline notifications

Admin Settings enables the feature for this relay instance; each bot's owner
also enables **Online/offline notifications** in the bot detail page's **Admin**
section. The switch saves on change; admin off disables it while preserving
the owner's checked value. Owner preference writes are rejected while the
global feature is off; history and state processing are unaffected. Both gates
default to off. Either switch controls only external delivery: observation,
debouncing, restart protection, latest-state persistence, owner-target
resolution, and eligibility diagnostics continue with admin off, owner off,
or both off. No Teams adapter/connector call or delivery retry is made when
either gate reads as off (bot-cache timing is described below). Admin off
preserves the owner's preference. Enabling either
gate does not replay earlier transitions. The bot must already have a personal
(one-on-one) chat with its owner; missing or ambiguous references only produce
`[presence] delivery evaluated` logs, never a fallback message.

Diagnostics are structured and event-driven, not per heartbeat/tick:
`startup protection` records active/end and the exact grace deadline;
`transport observed` records connection changes and the prior confirmed state;
`confirmed` records previous/next state, observed/confirmed times, stability
duration, and successful persistence. `delivery evaluated` independently
records `adminEnabled`, `botEnabled`, `targetResult` (selected/missing/ambiguous),
`targetSource` (new/legacy/null), stage, decision, and all suppression reasons.
For example, `admin_disabled`, `bot_disabled`, and `no_owner_conversation` can
appear together. Changes to either switch cancel only pending delivery and
leave state processing running. Actual delivery has separate `sent`/failure
logs. No message bodies, tokens, full references, or owner profile are logged.
Notification text is English:
`System Notification: ⚠️ Your bot <code-formatted name> is offline at 2026-09-13 09:16:35 (UTC+0).`
Online uses the check-mark icon and `is online`. Names containing backticks use
a longer Markdown code fence rather than interpolating executable Markdown.

The relay sends as the bot, independently of the laptop. It confirms online
after 10 seconds of stable connection and offline after 60 seconds following
transport detection. Reconnects shorter than 10 seconds do not erase a pending
failure window; a short disconnect of an online bot causes no duplicate online.
Every relay process starts with **300 seconds** of notification protection,
preserving the prior baseline until it can compare observed state. Clean
shutdown pauses evaluation before disconnecting sockets. Transport status is
not proof that the model/tools are ready, and relay downtime cannot self-notify.
Presence is passive: the client, auth, kick reasons, reconnect policy, transport
heartbeat, and Teams forwarding are unchanged. The existing SIGTERM shutdown
still emits SHUTDOWN and disconnects sockets; presence cleanup runs before it.
There is no additional SIGINT handler. Observer initialization/storage failures
are logged and retried without blocking relay startup. A bounded per-bot timing
snapshot captures connects/disconnects during initialization and retries;
loading the durable baseline never replaces those timestamps. Evaluation
starts only after loading succeeds, without replaying an event queue.
Socket observer callback
failures cannot prevent authorized connection setup, buffer draining, or teardown.
Notification registry reads use a separate cache, not the authentication cache.
Both eligibility and immediately-before-send bot checks use `reload('delay')`:
the first read is immediate, successful snapshots are shared across bots for
30 seconds, and expired concurrent reads coalesce. This does not defer the
notification itself. Bot-level notification preferences, lifecycle, owner and
display name may lag within that window, including changes made through the
local portal's main repository. A newly disabled preference may still permit a
new notification; a newly enabled preference may suppress one without later
replay. The owner-change guard also uses that snapshot. If the adapter await
crosses expiry, the second check refreshes before sending; refresh errors do not
fall back to expired data. The global notification gate is still read durably
at both stages. Current-state/generation checks and local settings-change
cancellation of pending delivery remain immediate.
If the original client does not automatically rejoin a server-initiated close,
record that behavior and reconnect manually; do not modify client policy to
make a presence test pass.

The latest `{state, confirmedAt}` is overwritten per bot in the existing
Registry table's `presence` partition, `RowKey=botAppId`; local JSON stores the
equivalent `presenceStates` array. This remains the restart baseline, independent
of historical retention. A separate `presenceevents` table (instance suffixes
apply, e.g. `presenceeventsI1`) records confirmed transitions per bot, including
event ID, state, previous state and UTC confirmation time. No heartbeat,
installation, message content, or actor history is recorded. Records start
with this feature; old logs/references are not backfilled. Both notification
switches may be off and transitions are still recorded.

Admin Settings controls `retentionDays` (default 7; range 1-365) and
`maxRecordsPerBot` (default 100; range 1-10000). **Both limits apply together**:
keep only the newest N records per bot that are also within the most recent D
days. Older records expire even below the count limit; excess recent records
are removed even inside the age window. Updating one limit preserves the other.
Cleanup physically removes expired/excess records
from this history store only, never the latest baseline or settings. Bounded
passes run at startup, hourly, and after retention changes, including inactive
bots. Long cleanups yield between passes and stop scheduling on shutdown.
The authenticated `GET /portal/bots/:botAppId/presence-events` exposes paginated
records to that bot's owner or an administrator. The Admin section displays
this history inline as a scrollable newest-first list with local time and UTC offsets,
loading/error states, and a Load more button. The JSON API remains available
for scripted callers, not as the user-facing history page.

History append precedes latest-baseline persistence; failure blocks notification
and is logged. In-process retries reuse the same event ID and timestamp, so
delivery retries and repeated ticks do not append new events. These two stores
are not an atomic transaction: an abrupt process loss between them can leave an
event whose baseline was not saved, and a subsequent process may record the
transition again. No durable outbox/distributed transaction is introduced.

The bot preference is a separate `presenceNotificationsEnabled` field.
The existing reference loader/migration is unchanged: select a unique
identity-verified new owner personal reference first, otherwise a unique
verified legacy reference; never guess among multiple new candidates.

Timers and retries are in memory. Explicit HTTP 429/5xx responses permit at
most three total attempts within ten minutes, respecting Retry-After; state or
gate changes cancel pending work. Other failures, missing message IDs, and
unknown network outcomes are logged without retry. A process loss after
baseline persistence can lose a notification; there is no durable outbox,
exactly-once guarantee, or replay after restart. A request already sent cannot
be recalled by subsequently disabling the feature.

Connection state is process-local, as is the existing Socket.IO routing. Run
one owning relay worker per logical instance; do not enable this feature on
overlapping workers that cannot observe each other's sockets.

### Force a TeamsLayer rebuild

The portal triggers this automatically after register/deprovision. To
force without going through the portal, restart the Web App:

```bash
az webapp restart -g <resource-group> -n <web-app-name>
```

### Rotate the cookie signing key

`TWIN_COOKIE_SECRET` is deprecated and ignored; each relay worker generates a
fresh 32-byte CSPRNG signing key in memory on startup. To rotate the signing key
immediately, restart the Web App:

```bash
az webapp restart -g <resource-group> -n <web-app-name>
```

All existing portal sessions become invalid and users sign in again via AAD SSO.

### Add an extra redirect URI (e.g. local dev)

```bash
az ad app update --id <app-reg-client-id> \
  --web-redirect-uris \
    'https://<your-relay>.azurewebsites.net/portal/auth/callback' \
    'http://localhost:3978/portal/auth/callback'
```

Note: this replaces the list — pass all URIs you want to keep.

## Delivery adapter contracts

Chat-thread sends opt in with `sendActivity.chatThread: { chatId, rootMessageId? }`
after Relay advertises `relayCapabilities: ['chat-threads-v1']` on each authenticated
socket connection. Main fails closed with `RELAY_UPGRADE_REQUIRED` when that token
is absent. Ordinary sends remain unchanged in both version combinations.
`conversationId` is the original authenticated parent Bot Framework reference,
never a logical child. Relay uses only its exact per-bot reference: a group chat
must match the reference ID, and a personal chat must match `MemberContext.chatId`
captured from authenticated inbound `channelData.chat.id`. Older personal references
without that metadata require fresh inbound activity; there is no inferred mapping.

The authenticated Connector posts to `replyChains/{rootMessageId}` when supplied,
or explicitly creates a new root with `/activities` when absent. Request routing
and identity fields cannot override the trusted reference. There is no retry,
route replay, or top-level fallback. `sendResult.upstreamStatus` preserves an
observed Connector HTTP status; failures retain `error.code: SEND_FAILED` plus a
sanitized `error.connectorCode` and `error.message` when Connector supplies them,
with `error.httpStatus` carrying the observed status for callers forwarding errors.
Transport/authentication failures without a response report unconfirmed delivery
without inventing a status. `updateActivity` and `deleteActivity` accept the same
optional `chatThread` address and capability guard: the authenticated parent remains
`conversationId`, while their Connector PUT/DELETE targets the physical chat's
`/activities/{messageId}`. Ordinary updates/deletes without that address are unchanged.
Native `teamsCommand` requests include authenticated `chatId`/`chatRootMessageId`
metadata only when Main advertises `chat-threads-v1`, preserving older strict clients.

Private Wiki proposals use `sendWikiProposal`, not `sendActivity`. Relay resolves the
registered owner's Teams identity in the original thread and posts only via the
targeted connector. Confirm/ignore uses `wikiProposalAction` on the owner-bound
socket. Relay matches the authenticated card activity and trigger; Main matches its
pending proposal. The last 1,024 triggers and cards per bot are retained in memory;
eviction/restart makes stale cards inert. Missing support on either side disables
delivery; never retry publicly or in DM. Ship both components together.
Updating an acknowledged targeted card omits recipient fields: Teams retains its
original audience and rejects attempts to set the recipient on PUT.
Wiki POST uses the shared targeted transport's response validation; POST and PUT
use an authenticated HTTP client without the SDK's request/response logging hooks.

Private Wiki delivery logs use `[wiki-proposal] delivery`, correlated by `requestId`
and `botAppId`. The `operation`, `stage` and `outcome` fields distinguish trigger
and receipt lookup, owner lookup/validation, Connector POST/PUT and receipt recording.
Failures include a bounded error class, HTTP status, identifier-shaped service error
code and sanitized service reason when available. SDK-flattened errors are decoded
only from the standard Axios status prefix and appended JSON error; outer request
fields are never logged. Never log card bodies, tokens, headers or raw responses.
Client-facing errors remain generic. A deployment clears the in-memory receipts:
use a newly authorized test card rather than expecting an old card to update.

`sendOwnerTargetedCard({ conversationId, card })` accepts an exact cached channel
thread or chat for the authenticated bot and tenant. Relay supplies the configured owner; the
client must never retry this event via `sendActivity`. Success includes a Teams
message ID. A timeout (including an old Relay) leaves delivery unconfirmed.
Channel memory approval submits use a silent receipt, never a public reply.
`updateOwnerTargetedCard({ conversationId, messageId, card })` refreshes the
acknowledged private card in place; it omits recipient fields, retains Teams'
original visibility, and never falls back to creating another message.

Quiet progress uses `notifyOwner: false`, with no public reminder or extra owner
mention. The Relay advertises `owner-targeted-cards-v1` for this option; Main must
not send private progress when that capability is absent. The configured owner
must resolve to a matching conversation member before quiet delivery.
Optional `chatThread: { chatId, rootMessageId }` is bound to the exact authenticated
parent reference and its observed physical chat. Private updates omit recipient
fields and preserve the original audience. No public or DM fallback is permitted.
Teams rejects targeted sends in bot one-on-one chats. For an authenticated
`personal` reference, Relay first verifies the configured Owner's membership,
then uses that already-private chat's normal activity API or its confirmed
`replyChains/{rootMessageId}` route. It selects this scope before sending,
not after a failed targeted attempt. Updates retain the same message ID.
Group chats and channels continue to require targeted delivery.

New Memory proposal cards and Wiki review/recovery cards include a native Adaptive
Card owner mention (`TextBlock` plus `msteams.entities`), bound to the configured
owner's Entra object ID. Relay adds it without changing the private recipient or
thread. The card and reminder display the registered owner name for Memory, and
the verified Teams member name (falling back to the current registry name) for
Wiki. Mention text is escaped; entity names retain the plain display name. Only
missing/blank legacy names retain the `Owner` label, without blocking delivery.
Existing-card updates and standalone Wiki status cards do not add mentions.
This presentation change needs only an updated Relay; existing Main requests work
unchanged.

Oversized Wiki cards in a compatible Main can use **Review complete proposal**
instead of embedding both complete versions. The existing Owner Portal agent
tunnel opens Console's read-only `#/wiki-review` route (carrying query
parameters so the target survives Portal sign-in); it is not the current
SharePoint document. Its scoped, rate-limited API returns stored proposal
metadata and each file/version separately as raw text. Only the original Teams
card can publish or ignore, using the existing immutable proposal and
conditional-write checks. Main must be online. Ordinary-sized cards and Relay
approval actions are unchanged; no Relay protocol upgrade or new dependency is
required. Previously posted size-error cards are not automatically replaced by
this path.

After a confirmed new Memory proposal or Wiki review/recovery card, Relay sends
one ordinary message in the same thread mentioning the configured owner:
"You have a proposal to review." The public message contains no proposal title,
body, author, card ID or attachment. Chinese cards use the equivalent Chinese
text. Original private recipients, actions and authorization remain unchanged.
Updates, standalone Wiki status cards and unconfirmed private deliveries do not
send reminders. Relay rechecks bot/owner authorization before the public send.
A reminder failure is logged as `[proposal-reminder] delivery unconfirmed` while
retaining the private receipt; it is not automatically retried, because repeating
the proposal could duplicate both the card and notification. The generic public
reminder reveals that a proposal exists and remains after the private card expires.
Teams notification settings still apply. Main's card `lang` selects reminder copy;
older Memory cards without `lang` use English.
For a non-personal Memory card submit, `[memory-card] action evaluated` records
the activity/thread IDs and either `forwarded` or the failed authorization check
names. It never logs card values, proposed memory, tokens or raw identities.
Correlate forwarded activity IDs with Main's `private card action received` marker.
No marker is not proof of a particular failure: check the authenticated inbound
request and Teams submit outcome before changing permission checks.

After a confirmed ordinary channel post or reply, Relay records a missing exact
bot/thread reference from its authenticated same-channel route and the Teams
receipt. New posts use the returned root ID; replies retain the existing root.
This lets bot-created collaboration threads receive private cards without a
human message first. Client-supplied routes and legacy-only references do not
qualify; existing exact references are not overwritten.
`[refs] outbound thread persisted` confirms storage; `outbound upsert failed`
retains the in-memory reference and uses the existing pending-write retry.
A ref-storage failure never changes a successful send receipt into a failed send.
Reload uses the same JSON/Table reference store. There is no migration or bulk
backfill: an old thread can acquire its own reference after a qualifying send.
Review pending proposals before an authorized recovery, since a newly available
route can make them eligible for the normal notification retry.

### 1. `agent` vs `bot` field rename in `@microsoft/agents-activity`

The SDK reads `reference.agent` (not `bot`) when building the continuation
Activity. `twin-relay/src/relay/outbound.ts:resolveRef` minimal-ref uses
`agent: {...}` correctly. **If you ever construct a `ConversationReference`
literal, use `agent`, not `bot`.**

### 2. Don't put a partial `conversation` in `activity`

The SDK's zod parses `activity.conversation` as a full `ConversationAccount`
— requires `id`. If you send `activity: { conversation: { name: '...' } }`
without id, zod throws (path: `conversation.id`), `onTurnError` swallows it,
and the send silently fails (messageId undefined).

**Use the top-level `conversationName` field** on the SendActivityRequest
instead of stuffing it in `activity`. See `twin-main/src/relay-client.ts`
interface, and the contract on the relay side in
`twin-relay/src/relay/types.ts:SendActivityPayload`.

### 3. SDK's default `onTurnError` posts boilerplate to Teams

If any throw bubbles up inside `continueConversation`, the default handler
sends "The agent encountered an error or bug" / "Please fix the source
code" to Teams — visible to the user. We override it in
`twin-relay/src/relay/teams.ts:buildTeamsLayer` to log-only.

**Don't remove that override.** If you do, every internal exception
becomes a user-visible Teams message.

## Troubleshooting

### Portal Deprovision stops with Azure 04606

App Service could not access a managed identity during a site identity PATCH.
Even a single detach may validate other bindings. The code does not identify
the affected binding. Leave the bot in `deprovisioning`; do not repeat the
PATCH, reset the status or delete resources to diagnose it.

1. Match the bot ID and UTC time with the Relay and Azure Activity logs
   (`Microsoft.Web/sites/write`, HTTP 400, extended code `04606`). Identify
   the exact Relay or identity provider site, including any migration endpoints.
   Record its system identity and user-assigned bindings with
   `az webapp identity show --ids <site-resource-id>`. Use an authorized reader
   to check each suspect ID with `az identity show --ids <identity-resource-id>`.
   Review the Portal principal's effective permissions, including inherited
   and cross-resource-group grants. A denied read does not prove deletion.
2. Reconcile bindings with the registry, providers and service dependencies.
   Correct missing access with the resource owner. Repair requires separate
   approval of the precise site, identities, maintenance window and recovery plan.
   Detach only confirmed stale bindings explicitly approved for removal.
   Preserve the system identity and all other bindings. Never replace the
   full map or delete an identity as a workaround.
3. Read back all bindings and check Relay and provider health. Stop on drift
   or uncertainty; resolve timeouts by reading state, not repeating a write.
   After repair, have the owner review the saved checklist and confirm
   **Permanently deprovision** once. Verify the intended resources are gone,
   the bot is `deprovisioned`, and unrelated bots still work.

### Portal login fails with `AADSTS50011: reply URL does not match`

The provision script didn't run or the redirect URI wasn't added. Ensure the
app registration's Web redirect URIs include
`https://<your-relay>.azurewebsites.net/portal/auth/callback`:

```bash
az ad app show --id <app-reg-client-id> --query "web.redirectUris" -o json
az ad app update --id <app-reg-client-id> --web-redirect-uris 'https://<your-relay>.azurewebsites.net/portal/auth/callback'
```

### After register, Teams says the bot "is unable to respond"

Look for `[outbound] SEND_FAILED` in relay logs. Usual cause: the new
bot's UAMI isn't propagated to the Web App yet (IMDS takes ~60s).
Workaround: wait 1 minute and retry. Persistent failure → restart the
Web App.

### `/api/messages` returns 401 for a known bot

The relay's TeamsLayer doesn't have that bot in its connections map.
Either:

- The bot was deprovisioned (check registry status column)
- The relay didn't rebuild after registration (check logs for
  `TeamsLayer rebuilt`). Force a rebuild with `az webapp restart`.

### Laptop WS connect fails with `INVALID_TOKEN`

Either:

- The laptop's AAD token doesn't have `twin.connect` scope. Check the
  laptop's `data/config.json` `aadScope`.
- The user has no bot registered. They need to register at `/admin`
  before connecting.

### Historical personal-chat IDs after reinstallation

Re-importing or reinstalling a Teams app package can cause Teams to rotate both
the `a:1…` conversation ID and the `29:…` user MRI for a personal chat.

### Teams inbound dead after an endpoint migration (outbound still works)

**Symptom:** after moving a bot's messaging endpoint to a new relay,
laptop→Teams replies work but Teams→laptop is silent. Relay logs show
**zero** `[inbound] cached bot=<appId>` for that bot; the laptop jsonl
has no `inbound activity` marker. Other bots on the same relay are fine.

**Cause:** `az bot update --endpoint` (or the portal Configuration blade)
updates `properties.endpoint`, but the **Microsoft Teams channel keeps a
stale endpoint binding** and never re-syncs. Portal-created bots get a
fresh channel against the new endpoint; a legacy bot whose endpoint was
flipped repeatedly does not.

**Confirm the break is Teams-channel-only** (rules out auth/registry):
temporarily enable DirectLine and POST a message through Bot Framework —
it hits the *same* endpoint Teams uses. If `[inbound] cached` appears for
DirectLine but not Teams, it's the channel binding.

```pwsh
# Diagnostic: prove BF->endpoint->relay->laptop works
az bot directline create -n <bot> -g <rg>
# ...POST via https://directline.botframework.com (watch relay log)...
az bot directline delete -n <bot> -g <rg>   # remove when done
```

**Fix — re-provision the Teams channel (server-side only):**

```bash
az bot msteams delete -n <bot> -g <rg>
az bot msteams create -n <bot> -g <rg>
az bot update -n <bot> -g <rg> \
  --endpoint https://<your-relay>.azurewebsites.net/api/messages
```

**No Teams app re-import needed** — the manifest binds only to the
botId, which is unchanged. Verify by sending a real Teams message (a Teams-
signed token can't be forged) and watching for `[inbound] cached`.

**Always verify INBOUND separately after a migration.**
`POST /api/twin/trigger` only exercises outbound and gives a false
"migration succeeded" — this bug hid inbound being dead for ~4 days.
