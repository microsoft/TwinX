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

## Relay configuration and migration

Manage provider groups in **Portal > Admin > Identities** (or via `/portal/admin/identity/*` JSON APIs, ETag/revision-guarded; changes apply hot without restarting the Relay).

- Each environment/instance uses its own Azure Table (`identityproviders<env>I<n>`) storing the provider catalog, optional uniform random selection candidates (`1–50` enabled providers), and per-bot routing/migration state.
- **Fail-closed routing:** Missing bot assignment uses the local Relay identity; missing providers or remote errors never fall back to local.
- **Explicit 4-step bot migration** (`POST /portal/admin/identity/migrations` with `{ botAppId, action, targetProviderId }`): `prepare` (attach & probe target) → `commit` (switch active routing) → `finish` (detach source) → `rollback` (re-attach source if needed). Manual bot resources are never migrated or deleted.
- **Single management writer:** Run one management writer per logical relay for provisioning/migration operations (runtime token requests are not serialized).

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

Roll out to an isolated test environment first, then to production. Keep old
attachments until delivery is confirmed. No automatic migrations, production
deployments, cross-relay provider sharing or speculative cross-region failover.
