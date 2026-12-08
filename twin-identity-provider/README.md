# Twin identity providers

An independent Node service. A relay owns its provider groups exclusively:
Teams endpoints, bot IDs, data and laptop connections stay on the relay;
only token acquisition moves. No runtime dependency on twin-relay.

Check your deployment's live Azure configuration and relay admin catalog
before operations; this README describes the service architecture and
parameterized tooling, not an authorization to deploy or change defaults.

## Topology and permissions

Each group owns one resource group containing its provider App Service and newly
created UAMIs/Azure Bots. The relay and business storage stay in their original
RG. The provider's ARM resource ID fixes the creation RG; its actual Azure
location fixes the UAMI region. Adding groups spreads identity attachments AND
per-RG resource counts; adding replicas of one App Service does neither.
Groups may share an App Service Plan, but then CPU/memory are not isolated.
Use the relay's region where possible and leave capacity headroom.
The Plan can live in a different RG from each provider; use its full ARM ID when
creating the app. Providers can reuse an existing Linux App Service Plan or run
on a dedicated Plan (for example a dedicated B1 Plan) when explicit capacity
isolation is needed. A separate Plan still requires explicit authorization.
This does not change provider or storage isolation. Scaling a shared Plan affects
all its apps. Moving an existing app to a different Plan is subject to Azure's same
region/OS/webspace and source/target Plan RG restrictions; it is not a catalog edit.

The relay's **system-assigned** service identity obtains an Entra v2 token for
`api://<provider-api-app-id>/.default`. The provider checks JWT signature,
issuer, audience, expiry, tenant, the exact owning relay service principal OID,
and rejects delegated user tokens. An API registration can be reused by groups;
the caller OID and provider ID still isolate each group. No client secrets.
Use a dedicated Entra API app registration per environment (e.g. separate TEST
and PROD app registrations) configured for v2 access tokens. Keep each
provider's `TWIN_IDP_AUDIENCE` and its relay catalog `audience` equal to its
environment's app ID. Changing the App Service setting recycles the provider;
the catalog update is hot and does not restart the relay.

Only bot UAMIs belong on a provider. Its own system identity is excluded from
token requests. Tokens minted by Azure are checked for the exact bot client ID
and tenant to reject managed-identity fallback to the wrong identity.

The provider needs no ARM management or registry permissions. Its system identity
only needs Blob Data Reader on its package container. The relay management
identity needs the existing UAMI/Bot permissions and permission to read/update
identity assignments on its provider App Services; scope grants to those
resources. Runtime token calls do not use this management identity.

## Versioned HTTPS API

All `/v1/*` routes require the owning relay bearer token and `providerId`.
Responses are `Cache-Control: no-store` and echo `providerId`, `botAppId` where
applicable, and the `x-request-id` correlation header.

| POST route | Request | Response |
|---|---|---|
| `/v1/status` | `{providerId}` | `{providerId, version:1, purposes}` |
| `/v1/token` | `{providerId, botAppId, purpose:"connector"}` | `{providerId, botAppId, purpose, accessToken, expiresOnTimestamp}` |
| `/v1/activity` | `{providerId, botAppId, purpose:"activity"}` | `{providerId, botAppId, purpose, expiresOnTimestamp}`; no ARM token returned |

Purposes map to fixed Connector and ARM scopes. Activity refresh only acquires
an ARM token to record identity activity; it never executes an ARM operation.
Unknown groups/bots/scopes, unauthorized callers, and the provider service
identity are rejected. Never expose an arbitrary scope/resource endpoint.
An identity which Azure's token endpoint has not yet recognized returns
`503 IDENTITY_NOT_READY` with `Retry-After`. Wrong identity tokens and
authorization failures are not treated as propagation delays.

`/api/health` is public liveness with the immutable package deployment ID; it
does not imply every mounted bot identity is ready. The old `/api/token`
prototype route exists only when `TWIN_IDP_BOT_APP_ID` explicitly pins its one
legacy bot, for rolling upgrades. New clients use `/v1/*`.

## Relay configuration and hot updates

Each environment AND relay instance has its own Azure Table:
`identityproviderstestI0`, `identityproviderstestI1`, `identityprovidersprodI0`,
etc. Even when two environments share a storage account they cannot read each
other's catalog through this store. Cloud startup requires explicit test/prod.
Local filenames also include environment and instance. The `catalog` row holds
the provider list/default and optional random candidate list; each `bot-<appId>` row holds routing and migration
state, including the captured creation RG and reserved Azure Bot resource ID.
Creation reservations use `creation-<name-hash>` rows in the same instance-scoped
store, fixing the provider before UAMI creation, including ambiguous ARM failures.

The pre-release `identityproviders` / `identityprovidersI<n>` tables are NOT
implicitly imported: they have no explicit environment boundary. Before upgrading
the prototype, return its test bot to a confirmed local attachment, then register
the new group through the supported admin API. Old tables remain dormant audit data.

Manage it at **Portal > Admin > Identities** using a provider table, dedicated
add/edit pages, new-bot availability checkboxes, a default selector and an optional
random-selection candidate list. There is no
JSON editor. Machine clients can use these authenticated
admin APIs (normal portal session/CSRF and delegated bearer protections apply):

- `GET /portal/admin/identity?format=json` returns `{value, revision, bindings, running}`.
- `POST /portal/admin/identity/catalog`, body below with the exact `revision`
  from the GET response. First initialization uses JSON `"revision":"new"`.
  An `If-Match` header is also accepted for the quoted Azure Table ETag;
  use the JSON field for the initial sentinel/local revisions.
- `POST /portal/admin/identity/migrations` with
  `{botAppId, action, targetProviderId}` starts one resumable step (202).
  Read status rather than blindly resubmitting. `targetProviderId` is needed
  for `prepare`; null selects local relay.
- `POST /portal/admin/identity/providers` upserts one provider's fields with
  the catalog revision; `/default` selects `providerId` (null = local).
- `POST /portal/admin/identity/selection` with
  `{randomProviderIds:["group-a","group-b"], revision}` enables uniform random
  selection for new identities. Use `randomProviderIds:null` to disable it and
  restore default/local selection. Changes are hot, configuration-only and
  revision-guarded. The catalog API accepts the optional `randomProviderIds`
  array too; omit that field for legacy selection.
- `POST /portal/admin/identity/providers/:id/retire` removes an unused group
  with the catalog revision, clearing completed rollback checkpoints. It refuses
  the current default, random candidates, assigned bots, unfinished identity
  creation reservations and unfinished migrations; Azure resources
  are not deleted by this operation.
- `POST /portal/admin/identity/probe` with `botAppId` checks the assigned
  Connector-token path and returns status/expiry, NEVER the token.
- `POST /portal/admin/identity/providers/:id/check` explicitly checks service-to-service
  authentication using the owning relay's identity. It returns status metadata only
  and does not save settings or change Azure resources; configuration saves never invoke it.

```json
{
  "providers": [{
    "id": "idp-01",
    "url": "https://my-twin-idp-01.azurewebsites.net",
    "audience": "<provider-api-app-id>",
    "resourceId": "/subscriptions/<subscription-id>/resourceGroups/rg-twin-idp-01/providers/Microsoft.Web/sites/my-twin-idp-01",
    "enabled": true,
    "maxIdentities": 400
  }],
  "defaultProviderId": "idp-01",
  "revision": "new"
}
```

`maxIdentities` is retained as a legacy storage key, but now means only an optional
UI warning threshold. The example value 400 is NOT a code default or admission
limit. New forms start empty. Exceeding a configured threshold never rejects
creation; the UI shows recorded assignments/reservations, not a live ARM count.
The relay no longer synthesizes an 800-resource preflight block. Actual Azure
quota/permission errors still surface normally. Changing the default affects
new creation only. "Available for new bots" does not disable existing bindings.

Random selection is opt-in and limited to 1–50 unique, explicit, enabled provider
IDs from this relay's catalog. Empty, duplicate, missing or disabled candidates
are rejected, not silently skipped; there is no fallback to another group/local
on selection or provider failure. Remove a group from the candidate list before
disabling or deleting it. Local relay is selected only through the legacy default
when random selection is off. The candidate list does not imply provider health
or enforce equal counts: each new identity has an independent uniform choice.
There is no cross-relay pool, least-loaded placement, per-token balancing or
automatic migration. Existing catalogs need no migration and keep default/local
behavior; saved bot bindings and explicit migration targets remain authoritative.
No provider-service upgrade is required: selection and reservations live in the
owning relay, using the unchanged `/v1/*` contract. Older relays ignore the new
candidate field and select their legacy default; their catalog writes can remove
that field. Do not mix management-writer versions, and finish/reconcile pending
creations before rolling the relay back to a version without creation reservations.

Configuration CRUD only validates shape/revision and writes this relay's store:
no provider HTTP request, ARM inspection, deployment, restart or identity mutation
occurs on save. You can register configuration before deploying the service.
Incorrect connection settings may fail when used; saving is not a health claim.
Stable IDs and referenced Azure resource IDs cannot be repurposed underneath
bots; add another configuration for a different service. "Delete configuration"
(the legacy `/retire` API) removes database configuration/completed rollback
references, not Azure resources. Configuration
updates invalidate the writer's cache immediately; other readers refresh within
30 seconds. Existing SDK adapters resolve routing on token calls, before cache
lookup, so no restart/rebuild is required. Tokens remain memory-only, are
refreshed before expiry and concurrent requests are coalesced.

**Missing bot assignment means legacy/local. Missing provider,
storage errors and remote errors never mean local fallback.** The prototype's
`TWIN_IDP_URL/AUDIENCE/BOT_IDS` relay settings are no longer routing inputs.
After upgrade, explicitly enroll prototype bots using migration prepare/commit.

## Lifecycle and migration

The relay owns ARM PATCH. New bot creation durably reserves the selected provider
against its UAMI/Azure Bot names before ARM creation, then captures the selected group's RG,
creates the UAMI there, reserves its Azure Bot ID and attaches to the provider.
Azure Bot creation and Teams channel setup use that captured location even if the
default changes mid-creation. Registry rows persist `azureBotResourceId` alongside
`uamiResourceId`; Table and JSON backends preserve both, including manual ownership.
Retrying the same names, including after a process restart or candidate-list
change, resumes the reserved group rather than drawing again. Removing it from
new-bot availability does not reroute the reservation. Failed reservations remain
visible on the Identities page and protect referenced provider resource IDs;
there is no automatic expiration or unsafe reassignment. A new registration with
new resource names is a new identity, not a retry of the previous reservation.
New remotely hosted bots stay `pending` until a Connector token can be obtained,
with a bounded three-minute wait for explicit identity-propagation responses.
Only then are they activated and exposed to the SDK adapter. If the wait fails,
the pending row and exact resource IDs remain visible rather than reporting a
usable bot. Explicit ARM 429s retry the same request/path up to five attempts
within a two-minute retry window, honoring Retry-After headers or the Azure
response's retry hint. Ambiguous PATCH timeouts still use read-back reconciliation.
Deletion uses stored resource IDs, not current provider/default. Legacy bot rows
without an Azure Bot ID retain the original relay RG fallback; do not repurpose
the relay's global Azure RG setting to select a provider. Legacy rows pointing
outside that RG without a stored Azure Bot ID require ownership reconciliation
before deletion; the upgrade must not turn an old imported resource into an
automatically deletable one. Deletion
detaches all current/migration attachments before deleting the identity resource.
Activity refresh follows the bot's assigned provider.

Migration is explicit and per bot:

1. `prepare`: persist source/target, attach target, and probe a
   token from that target. Routing still uses the source.
2. `commit`: recheck readiness, then persist the target as current. Source
   attachment is retained. Observe real Teams receive/reply.
3. `finish`: recheck target, detach source, confirm ARM state, persist finished.
4. `rollback`: even after finish, attach/probe source first, persist source routing,
   detach target, persist rolledBack. A failed cleanup remains resumable.

Durable checkpoints and errors survive restarts; in-flight tasks do not.
Resume the same step after inspecting status. Prepare does not auto-commit,
commit does not auto-finish. ARM acceptance or timeout is not proof of binding:
read back the actual attachment, including after a successful PATCH.
Failed provisioning reservations are retained for diagnosis, not silently freed.
Manual bot resources are never migrated or deleted by these operations.

**Management topology:** this release uses one management writer/process per
logical relay, with serialized management operations; token traffic is not
serialized. Do not run simultaneous provisioning/migration writers across
replicas until a durable per-App-Service lease is implemented. HTTP request
retries on one writer are coalesced/revision-guarded. Independent relays own
independent provider groups and tables.

## Legacy compatibility and manual version rollback

Original bot fields remain intact and added resource-ID fields are optional for
legacy records. No provider assignment means the original local identity path.
Changing the default affects new creation only; it never rewrites existing bots
or Azure attachments. The Bots page shows the actual assignment and offers a
Provider column filter, including Local.

Version rollback is an operator's normal deployment action, not an additional
workflow managed by this feature. Reverting to a pre-provider binary restores
legacy capabilities for original local bots; it cannot add remote-token support
to that old binary. If remote-only bots must also work on a fallback version,
that version needs the provider adapter or their identities need a reachable
local attachment. There is no automatic dual-mounting or cloud reconfiguration
when an operator edits catalog values or changes code versions.

## Provision and deploy a group

Create a dedicated group RG in the same subscription, then an App Service with a
system identity and HTTPS only. Do not copy a relay app or its registry permissions.
The admin catalog is the explicit permitted provider/RG directory; arbitrary
caller-supplied RGs are not accepted by registration. Configure:

- `TWIN_IDP_TENANT_ID`: tenant UUID.
- `TWIN_IDP_AUDIENCE`: API registration client ID (v2 access tokens enabled).
- `TWIN_IDP_PROVIDER_ID`: stable group ID matching the relay catalog.
- `TWIN_IDP_CALLER_OID`: owning relay system identity's principal/object ID.
- `TWIN_IDP_SERVICE_CLIENT_ID`: provider system identity's application/client ID.
- `PORT`: optional, defaults to 8080.

Grant the relay management identity the narrow attachment-management permissions
on the new App Service. Deploy this package, then add the provider via the admin
API. The relay can use the new group immediately without restarting.
The provider accepts newly attached bot identities without restarting it.

Provisioning and package deployment require explicit environment, instance,
subscription, tenant, and target Azure resource parameters (no built-in
defaults). The scripts target only the named provider App Service; they cannot
target a relay app, create/scale a Plan, switch a default or migrate a bot.
`--plan-only` validates all parameters and prints the target plan offline.
The target RG must already exist with `Contributor` granted to the relay
management identity.

```bash
node scripts/provision.mjs \
  --tenant-id <tenant-id> --subscription-id <subscription-id> \
  --environment prod --instance-id 0 \
  --resource-group rg-twin-idp-01 --web-app-name my-twin-idp-01 \
  --service-plan-resource-id /subscriptions/<subscription-id>/resourceGroups/rg-twin-prod/providers/Microsoft.Web/serverfarms/my-twin-plan \
  --relay-resource-group rg-twin-prod --relay-web-app-name my-twin-relay \
  --storage-resource-group rg-twin-prod --storage-account mytwinstorage \
  --package-container idp-01 --provider-id idp-01 --plan-only

node scripts/deploy.mjs \
  --tenant-id <tenant-id> --subscription-id <subscription-id> \
  --environment prod --instance-id 0 \
  --audience <provider-api-app-id> \
  --resource-group rg-twin-idp-01 --web-app-name my-twin-idp-01 \
  --service-plan-resource-id /subscriptions/<subscription-id>/resourceGroups/rg-twin-prod/providers/Microsoft.Web/serverfarms/my-twin-plan \
  --relay-resource-group rg-twin-prod --relay-web-app-name my-twin-relay \
  --storage-resource-group rg-twin-prod --storage-account mytwinstorage \
  --package-container idp-01 --provider-id idp-01 --plan-only
```

The deployer uses AAD-only Run From Package in the configured storage account
and a dedicated per-provider container. It reads the owning relay's actual
environment/instance and system principal before configuring caller
authorization. Provisioning grants the relay management identity access only to
the group RG; the provider runtime receives only package-container read access.
Deploy relay changes separately using `twin-relay/scripts/deploy-external.mjs`.

**ARM preflight compatibility:** `--plan-only` does not exercise Azure CLI
read-backs. The deploy helper checks both `serverFarmId` and `appServicePlanId`
from the authoritative site ARM read-back before deployment. Do not disable the
target check, retarget the Plan, or treat `--plan-only` success as a deployment.

## Diagnostics and rollout limits

Correlate both services by `requestId`, provider ID and bot ID, then the relay's
activity/conversation IDs. Logs cover authentication, route/cache decisions,
identity acquisition, expiry, status, duration, errors and migration checkpoints.
Never log token values or authorization headers. Relay traces also enter its
existing App Insights/Log Analytics workspace; provider emits structured JSON
to App Service console logs.

Roll out to TEST, then a small explicitly approved production cohort. Keep old
attachments until delivery is confirmed. No automatic migrations, production
deployments, cross-relay provider sharing or speculative cross-region failover.

## Bounded 50-bot TEST exercise

The standard registration workflow retains its 10-bot/user cap. Only a TEST
administrator explicitly supplying `X-Twin-Test-Batch: identity-provider-50`
can use the 100-bot cap needed to retain an existing test fleet plus 50 new bots.
This header has no effect for non-admins or PROD. Consent, creator authorization,
async request-ID deduplication and real Azure service limits still apply.
Use the normal `/portal/register` endpoint, record all 50 request IDs/outcomes,
verify actual ARM resource locations and Connector probes, and observe provider
uptime through each assignment. Cross-RG totals above 800 do not raise a single
RG's quota. Do not artificially fill or modify a production RG to manufacture
that baseline.
The harness can continue after a known failed creation with `-RetryFailedIndex`
and `-ConfirmedNoResources`, but only after the operator has verified the failed
attempt left no bot/identity resources. It preserves the old request ID/error
and all successful samples. Each invocation records a separate uptime segment
so intentional deployment restarts are not mistaken for identity-PATCH restarts.
