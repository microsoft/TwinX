# twin-relay

Shared TwinX bot service: one Azure App Service hosting a **multi-bot
relay** + **management portal** for an entire organization or team.

Each user has their own Azure Bot identity (so Teams routes
correctly and manifests are unique), while the App Service, App Service
Plan, Entra ID app registration, and Web App are shared.

## Prerequisites & Operations

- **Runtime:** Node.js `>=22` (matching `.node-version` `24` for local dev / `22 LTS` on Azure App Service) and Azure CLI (`az`) for provisioning/deployment.
- **Self-hosted deployment:** Follow [Self-Hosted Single-Tenant Deployment Guide](../docs/deployment.md) (`scripts/provision-external.mjs` + `scripts/deploy-external.mjs`).
- **Day-2 operations & troubleshooting:** See [Day-2 Admin Operations](../docs/deployment.md#day-2-admin-operations) and [Troubleshooting Guide](../docs/troubleshooting.md).

## Shared local/cloud composition

The production entrypoint and local tests reuse `registry/runtime.ts` for
repositories, `http.ts` for compression and request/header handling, `peer/runtime.ts`
for Peer qualification and delivery, and `portal/peer-bindings.ts` for Portal
reads and mutations. Local execution does not maintain a separate Network page
or bypass the native Peer scope checks.

Portal authentication and Azure resource dependencies can be supplied
by an embedding host; production defaults remain `buildAuth` and `AzureOps`.
The local login provider retains the native session contract and sign-in hooks.

## Source-only local client distribution

The open-source TwinX distribution is **source-only** (no Relay-hosted binary installers or remote self-update). The Portal bot detail page provides a single combined bot `.zip` for both local Console onboarding and Teams app upload. See [Self-Hosted Single-Tenant Deployment Guide](../docs/deployment.md#part-b--end-user-setup-per-user) and [Updates and maintenance](handbook/updates-and-maintenance.md#upgrade-twinx) for source setup and offline `.zip` upgrade commands.

## Teams installation manifest

The default template uses Teams manifest schema **1.30** (app version **1.2.11**) with 12 shared slash commands, 3 personal prompt commands (`/help`, `/diagnose`, `/usage`), targeted messages, and channel features. Downloaded ZIPs bundle the bot's icons, `twin-config.json`, and `README.txt` for both local Console onboarding and Teams app upload. Manage active manifest revisions in **Admin > Manifest templates** (enabling a new revision affects new downloads only; existing Teams installs update when re-uploaded).

## Peer Network client eligibility

The admin Creator and Network eligibility allowlists have independent forms
and Save buttons. Saving one leaves the other unchanged; only Network saves
trigger Peer reception synchronization.

Signed-in users with Creator eligibility can explicitly self-enroll at
`/portal/peer/join` (same-origin POST; appends the authenticated session UPN
to `network_users` and runs one-time bot reception sync). Enrollment does not
grant Creator or admin access. The Network page displays live connection status
(**Online**, **Offline**, or **Status unknown** — distinct from capability
card availability) across Topology and Directory views, omitting confirmed
`deprovisioned` records from presence-enabled batches.

On each relay connection, the client asynchronously requests
`getPeerNetworkEligibility` over its authenticated bot socket. Only owners in
`networkUsers` can see or change the local Peer Network setting; admin status
does not grant eligibility. The first eligible lookup enables Peer Network if
no preference is saved. An explicit OFF remains OFF across reconnects and
restarts. A failed lookup is treated as ineligible without delaying ordinary
Teams processing or changing the saved preference.

## Bot icons & registration limits

Registration supports the full bundled Microsoft Fluent Emoji preset library (`public/preset-icons/`, 1,595 icons — refreshable via `node scripts/fetch-preset-icons.mjs`) or custom PNG/JPEG/WebP uploads (default outline generated from `public/favicon.svg`). Automatic registration uploads the color icon to Azure Bot Service as an inline `iconUrl`. Default per-user bot cap is **10** (configurable per-user `0–1000` in **Portal > Admin > Users**).

## Product page & Handbook

`GET /` serves the self-contained TwinX introduction and handbook table of contents (`Cache-Control: private, no-store`, built from `public/index.html` and `handbook/` into the active content pack) behind the existing Portal Entra sign-in, while `/portal` serves the management Portal and `/portal/guides` serves the bundled end-user Handbook (also readable via `GET /portal/guides?format=json` and `GET /portal/guides/:slug?format=json`).

Authoring sources:

- `handbook/contents.json`: ordered chapter slugs, titles and descriptions driving the homepage TOC and guide navigation.
- `handbook/<slug>.md`: chapter prose (raw HTML disabled in Markdown).
- `handbook/handbook.css`, `handbook/layout.mjs`, `handbook/ui-guides.mjs`: scoped guide layout and UI maps compiled at build time.
- `public/index.html`: product-page template with `<!--HANDBOOK_TOC-->`.
- `public/portal/guidance/*.png`: authenticated screenshot assets bundled into the pack.

Run `npm run handbook` to rebuild the handbook content pack (`.handbook-out/book.json` by default); `npm run build` and `npm run bundle` compile it into `public/handbook/book.json` automatically. Redeploy with `node scripts/deploy-external.mjs` to publish updated handbook content.

## Architecture

```
       Teams ←→ [<your-relay>.azurewebsites.net]  ←WS→ [twin-main on user's laptop:7321]
                ├ /api/messages   (multi-bot bot framework)
                ├ /portal/*       (AAD portal)
                └ /twin           (Socket.IO, Entra JWT / jose JWKS)
```

Inbound: Teams hits `/api/messages` with a JWT whose `aud` is the bot's
appId. The SDK's `authorizeJWT` uses the `connections` map (built from
the registry) to verify against the correct `clientId` per request. The
inbound handler picks the right `CloudAdapter` (per botAppId) and forwards
the activity over WebSocket to the owning user's laptop.

Outbound: laptop sends `sendActivity` → the relay uses the bot bound to
the authenticated WebSocket → selects that bot's adapter →
`adapter.continueConversation` mints a Bot Framework token via the bot's
UAMI. Teams enforces that the bot is installed in the target conversation.

**Bot Framework SDK notes (`@microsoft/agents-activity`):**
- `ConversationReference` uses `agent`, not `bot`.
- Pass `conversationName` at the top level of `SendActivityRequest` (not a partial `activity.conversation` without `id`).
- Keep the log-only `onTurnError` override in `src/relay/teams.ts:buildTeamsLayer` so internal exceptions do not post boilerplate errors to Teams.

## Read-only membership transport

The authenticated `/twin` socket supports `readMembers` → `membersResult` using only persisted Bot Framework references (15s deadline, default 200 raw rows, opaque 5-minute cursors, no Graph permissions required). See [`protocol/README.md`](../protocol/README.md#core-event-summary) for the wire contract.

## Project layout

```
twin-relay/
├── src/
│   ├── index.ts              # Boot wiring
│   ├── config.ts             # Env vars
│   ├── shared/log.ts
│   ├── relay/                # Multi-bot relay (port of twin-relay/, ownerOid-partitioned)
│   │   ├── auth.ts           #   AAD JWT verifier for /twin WS
│   │   ├── outbound.ts       #   Laptop → Teams: bot-scoped adapter
│   │   ├── refs.ts           #   ConversationReference helpers
│   │   ├── refs-store.ts     #   Persistence for conversation references
│   │   ├── state.ts          #   Per-bot socket, buffer, and reference state
│   │   ├── teams.ts          #   buildTeamsLayer + /api/messages
│   │   ├── types.ts          #   WS protocol
│   │   └── ws.ts             #   /twin namespace
│   ├── registry/             # Azure Table registry; JSON backend for local dev/migration
│   │   ├── backend.ts        #   Storage abstraction
│   │   ├── table-backend.ts  #   AAD-authenticated Azure Table implementation
│   │   ├── json-backend.ts   #   Local development and migration source
│   │   └── bots-repo.ts      #   Typed CRUD
│   └── portal/               # /admin/* pages
│       ├── auth.ts           #   OIDC auth-code+PKCE against shared app reg
│       ├── azure-ops.ts      #   ARM REST via DefaultAzureCredential
│       ├── bot-icon.ts       #   Shared Teams ZIP + portal icon resolver
│       ├── pages.ts          #   Server-rendered HTML
│       ├── routes.ts         #   Express router
│       ├── teams-zip.ts      #   Manifest + icons → zip
│       └── zip-filename.ts   #   Safe ZIP download filename/header
├── public/                   # Default Teams icons
│   ├── default-color.png
│   └── default-outline.png
├── scripts/
│   ├── build-handbook.mjs
│   ├── bundle.mjs
│   ├── copy-static.mjs
│   ├── make-default-icons.mjs
│   ├── provision-external.mjs  # Cross-platform Azure & Entra provisioning
│   └── deploy-external.mjs     # Cross-platform esbuild bundle + Run-From-Package deploy
├── package.json
├── tsconfig.json
└── README.md
```

## Build / Deploy

```bash
# Local typecheck and build
npm ci
npm run build

# Provision Azure (one-time, parameterized)
node scripts/provision-external.mjs --help

# Deploy a build (parameterized Run-From-Package)
node scripts/deploy-external.mjs --help
```

Provisioning and deployment are fully parameterized (no hardcoded subscription,
tenant, or resource-group defaults) and ensure the `adminsettings` Azure Table
with AAD RBAC.

## Configuration

Set in App Service ▸ Configuration (the provision script does this for
you):

| Key | Value |
|---|---|
| `TWIN_AAD_TENANT_ID` | Your Microsoft Entra tenant ID |
| `TWIN_AAD_AUDIENCE`  | Your shared Entra app registration client ID |
| `TWIN_AAD_REQUIRED_SCOPE` | `twin.connect` |
| `TWIN_PUBLIC_BASE_URL` | `https://<your-relay>.azurewebsites.net` |
| `TWIN_AZURE_SUBSCRIPTION_ID` | Subscription that hosts per-user bots |
| `TWIN_AZURE_RESOURCE_GROUP` | Resource group for per-user bot resources |
| `TWIN_ADMINS` | Comma-separated admin entries. Each is a work email (`user@contoso.com`), a `*@domain` wildcard, or an AAD object id. Empty = no admins. |
| `TWIN_COOKIE_SECRET` | **Deprecated (ignored).** Runtime always generates a process-ephemeral 32-byte CSPRNG signing key |
| `RUNNING_ON_AZURE` | `1` |

### Optional Twin Peer exchange

Peer exchange is disabled unless both authentication settings below are present. Enabling
it also requires the existing Azure Table registry mode and `TWIN_TABLE_ENDPOINT`;
the relay creates instance-scoped `peerrouting`, `peerinbox`, and `peertasks`
tables using token credentials.
The inbox remains durable after laptop disconnects, but delivery is best effort
and is not claimed to be exactly once.

| Key | Meaning |
|---|---|
| `TWIN_PEER_AUDIENCE` | Peer service Entra audience used for Relay→Peer tokens. |
| `TWIN_PEER_RELAY_AUDIENCE` | Relay peer-ingress Entra audience used for Peer→Relay tokens. |

Configure the Peer service catalog and chat/channel routing via `GET`/`PUT /portal/admin/peer-routing` (unmapped scopes fail closed). Relay uses its system-assigned identity for Relay→Peer calls and validates Peer→Relay bearer tokens against `TWIN_PEER_RELAY_AUDIENCE` (no secrets or connection strings). Committed Peer text is Teams-first (forwarded only after a confirmed Teams `messageId`), and owners control per-bot reception via **Accept Peer messages** on `/portal?tab=network`. See [`twin-peer-service/README.md`](../twin-peer-service/README.md) and [`protocol/README.md`](../protocol/README.md#peer-event-summary-peerdts) for the Peer API and wire contracts.

## How a user onboards

For the complete end-user onboarding steps, see [Self-Hosted Single-Tenant Deployment Guide](../docs/deployment.md#part-b--end-user-setup-per-user) and [Get started](handbook/get-started.md).

**Relay-side registration behavior:**

- Prerequisite: the user's account must be on the creator allowlist (`/portal/admin/creators`; admins bypass this gate).
- Automatic creation runs as a background operation while the page checks its
  status. If the identity PATCH times out, the relay checks the exact UAMI
  binding once per minute for up to 15 minutes, without resending the PATCH.
  Successful PATCHes continue immediately; other errors remain errors. After a
  minute of waiting, the page explains that provisioning is still in progress.
- The form blocks repeated submissions (including after consent), and the relay
  coalesces concurrent auto-creation requests from the same owner. Request IDs
  remain replayable for one hour after completion. Operation status and these
  guards are local to a relay process, not durable across restarts or shared
  across workers. If status is lost, check the bot list/Azure resources before
  retrying; the page does not automatically resubmit creation.

## Telemetry

- `GET /api/health` — returns liveness, deployment markers, and runtime flags
  (`status: 'ok'`, `authValidator: 'jose'`).
- `GET /api/twin/relay-stats` — connected owners, buffered activities,
  cached refs, outbound in-flight
- socket auth logs — privacy-safe events with only validator, outcome,
  `botAppId`, and handshake client version
- Admin Settings — `GET`/`POST /portal/admin/settings` (JSON with
  `Accept: application/json`): shared plain-text **Bot offline auto-reply**,
  presence notifications, Peer controls, and CSP settings. Cloud uses one
  ETag-protected singleton entity in Azure Table `adminsettings`
  (`PartitionKey=portal`, `RowKey=settings`); local development uses
  `admin-settings.json`.
  The offline reply cache refreshes within 30 seconds only when an offline
  message needs it. The default keeps the prior wording and uses
  `{{twinName}}` once for the bot's actual display name; only the first exact
  occurrence is replaced.
  Local development never rewrites `portal-settings.json`.
- Bot availability — the existing `status=active|disabled` remains the owner's
  setting. Optional `adminEnabled=true|false|null` overrides it; null/absent
  inherits status. Owners enable/disable from the bot page; admins set
  inherit/enabled/disabled from Admin Bots. Disabled message activities are
  not forwarded or buffered and receive one direct plain reply naming whether
  owner or admin disabled the bot.

## Logs

`az webapp log tail -g <resource-group> -n <web-app-name>` — filter
on `[inbound]|[outbound]|[ws]|[portal]` to focus.
