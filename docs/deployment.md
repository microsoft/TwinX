# Self-Hosted Single-Tenant Deployment Guide

This guide explains how an organization deploys **TwinX** end-to-end in its own Microsoft Entra ID tenant and Azure subscription — with **zero long-lived client secrets** and **zero storage account keys**.

> **Scope (v1):** Global Commercial Cloud single-tenant self-deployment. Personal consumer-only Microsoft Accounts (without an M365 Teams organization), sovereign/government clouds, and cross-customer SaaS multi-tenancy are out of scope.

---

## Architecture

```text
  [Microsoft Teams]  <── Bot Framework ──>  [Your Organization's Azure Relay & Portal]
   (your tenant)                             (single-tenant Auth App + OAuth Storage)
                                                           ▲
                                        WebSocket (native MSAL / OIDC session)
                                                           │
                                           [Employee's Local twin-main] ──> [Copilot CLI]
```

- **Organization Admin (Part A — once per org):** Enables Teams custom app upload, provisions the Azure Relay/Portal and single-tenant Entra Auth App with cross-platform Node scripts, and deploys `twin-relay`.
- **Each Employee (Part B — per user):** Signs in to your Portal in a browser to register their personal TwinX bot, downloads their combined bot `.zip`, runs `twin-main` locally, signs in via native MSAL (no Azure CLI or Azure subscription needed), and uploads the same `.zip` in Teams.

---

## Prerequisites

### Organization & Cloud (Admin)
- **Microsoft Entra ID tenant** (Global Commercial Cloud) with **Microsoft 365 / Microsoft Teams** licenses.
  - **Solo / small-team self-hosting:** A single-seat commercial tenant works without a custom domain (`*.onmicrosoft.com` is supported) — for example **Microsoft 365 Business Basic** (full Teams chats, channels, and Admin Center) or **Entra-backed Teams Essentials**, or an eligible **Microsoft 365 Developer Program E5 sandbox** for development/testing.
- **Azure subscription** attached to that **same Entra tenant** with quota for at least 1 Linux App Service Plan (`B1` or higher).
  - If your personal Azure subscription currently lives in a consumer Microsoft Account directory instead of your commercial Entra tenant, create the subscription under the commercial tenant's admin account or transfer its directory (**Azure Portal → Subscriptions → Change directory**) before running provisioning.
- **One-time admin roles:**
  - **Azure:** `Owner` (or `Contributor` + `User Access Administrator`) on the target subscription or resource group.
  - **Entra ID:** `Application Administrator` or `Cloud Application Administrator`.
  - **Teams:** `Teams Administrator` or `Global Administrator` (to allow custom app upload).
- **Admin workstation:** Node.js 24+ (see `.node-version`) and Azure CLI (`az`). Note: the deployed Azure Linux App Service runs on `NODE:22-lts`, while local provisioning/development and `twin-main` use Node.js 24+.

### End-User Workstation
- **Node.js 24+** (matching `.node-version`) and **GitHub Copilot CLI** (`@github/copilot`).
- **Model access:** Sign in with an active **GitHub Copilot subscription** (`node dist/index.js login`) or configure a **BYOK (Bring Your Own Key)** provider supported by GitHub Copilot CLI (`copilot` CLI provider configuration).
- **No Azure CLI (`az`) or Azure subscription is required** for end users — `twin-main` authenticates directly via native MSAL.

| Platform | Relay Auth (Native MSAL) | Local OS Sandbox (Default ON) | Notes |
|---|---|---|---|
| **Windows 11 / 10** | Windows WAM (`ms-appx-web://...`) with OS-encrypted cache | **MXC** (`ProcessContainer`) | Recommended host for seamless WAM SSO; install Visual Studio C++ Build Tools only if `better-sqlite3` has no prebuilt binary for your Node ABI |
| **macOS** | Browser loopback PKCE (`http://localhost`) + Keychain cache | **Seatbelt** | Xcode Command Line Tools if native SQLite rebuild is needed |
| **Linux / WSL** | Browser loopback PKCE (`http://localhost`) | **Bubblewrap (`bwrap`)** | Install Node.js 24+ via NodeSource / `nvm` / `fnm` (default `apt` ships older Node); headless Linux without `libsecret-1.so.0` falls back to in-memory MSAL cache |

---

## Plan outbound access

Sandboxed commands and local stdio MCP servers deny outbound and host-local connections by default. This policy does **not** restrict the `twin-main` host process or the Azure Relay. Your organization must configure their outbound controls separately.

| Component | Required Outbound Destinations (HTTPS / WSS 443) | Purpose |
|---|---|---|
| **Azure Relay (`twin-relay`)** | `login.microsoftonline.com`, `*.botframework.com`, `smba.trafficmanager.net`, `*.table.core.windows.net`, `management.azure.com` | Entra OIDC / JWKS, Bot Framework Teams delivery, OAuth Azure Tables, Portal ARM bot provisioning |
| **Azure Relay (optional)** | Your self-hosted `twin-peer-service` / `twin-identity-provider` origins, Azure Monitor / App Insights ingestion endpoint | Optional Peer A2A routing, UAMI broker, optional telemetry |
| **User Workstation (`twin-main`)** | `https://<your-relay>.azurewebsites.net` (HTTPS & WSS), `login.microsoftonline.com`, `github.com`, `api.github.com`, `api.githubcopilot.com` (or your BYOK endpoint), `registry.npmjs.org` (at setup / on-demand WorkIQ install) | Relay `/twin` WebSocket, native MSAL sign-in, Copilot CLI model inference, npm dependency install |

- **Azure:** If your policy requires default-deny egress, route App Service outbound traffic through VNet integration and Azure Firewall, permitting the Relay destinations above.
- **Workstations:** Apply endpoint firewall or proxy policy to the `twin-main` host process. If sandboxed tools need network access, [opt in per destination](../twin-relay/handbook/security-and-privacy.md#restrict-network-access-for-tools). Verify permitted and blocked requests before rollout.

---

# Part A — Organization Admin Setup (Once per Org)

## Step A1 — Enable Teams Custom App Upload

Sign in to [Teams Admin Center](https://admin.teams.microsoft.com) as your tenant's Teams or Global Admin:
1. Go to **Teams apps → Setup policies → Global (Org-wide default)**.
2. Set **Upload custom apps** to **On** and click **Save**.

> On a newly created tenant, Teams setup policy changes can take up to a few hours to propagate before **Upload a custom app** appears in the Teams client.

---

## Step A2 — Provision Azure & Entra Resources (Secretless, Cross-Platform)

Sign in to Azure CLI targeting your organization's tenant:

```bash
az login --tenant "<TENANT_ID>"
az account show
```

Preview the exact resource plan offline first with `--plan-only`:

```bash
node twin-relay/scripts/provision-external.mjs \
  --tenant-id "<TENANT_ID>" \
  --subscription-id "<SUBSCRIPTION_ID>" \
  --region "eastus2" \
  --resource-group "rg-twinx-prod" \
  --web-app-name "contoso-twinx-relay" \
  --admins "admin@contoso.example" \
  --plan-only
```

Run live provisioning (omit `--plan-only`):

```bash
node twin-relay/scripts/provision-external.mjs \
  --tenant-id "<TENANT_ID>" \
  --subscription-id "<SUBSCRIPTION_ID>" \
  --region "eastus2" \
  --resource-group "rg-twinx-prod" \
  --web-app-name "contoso-twinx-relay" \
  --admins "admin@contoso.example"
```

### What `provision-external.mjs` creates
- **Azure Resource Providers** (`Microsoft.ManagedIdentity`, `Microsoft.Web`, `Microsoft.Storage`, `Microsoft.BotService`): checks registration state and registers any missing provider on fresh subscriptions (already-registered providers are skipped without subscription-level writes).
- **Resource Group** and **Portal UAMI** (`<web-app-name>-portal-id`), granted `Contributor` on the RG so the Portal can provision per-user Azure Bot resources automatically.
- **Linux App Service Plan** (`B1` default) + **Web App** (`NODE:22-lts`, HTTPS-only, TLS 1.2+, FTPS disabled) with both **System-Assigned Identity** and the **Portal UAMI**.
- **OAuth-only Storage Account** (`allowSharedKeyAccess=false`, `defaultToOAuthAuthentication=true`) + 4 Azure Tables (`registry`, `adminsettings`, `conversationrefs`, `presenceevents`) via AAD RBAC.
- **Single-tenant Entra App Registration** (`AzureADMyOrg`, `<web-app-name>-auth`):
  - Exposes `api://<AUTH_APP_ID>` with delegated scope `twin.connect`.
  - Configures Public Client redirect URIs (`ms-appx-web://Microsoft.AAD.BrokerPlugin/<AUTH_APP_ID>` for Windows WAM and `http://localhost` for cross-platform browser loopback PKCE).
  - Configures a **Workload Identity Federation** credential trusting the Portal UAMI (`audience=api://AzureADTokenExchange`) — **zero client secrets**.
- **Web App Settings** enabling `TWIN_WAM_OIDC_ENABLED=true` and ephemeral CSPRNG cookie signing (no stored signing secret).

Record the **`Auth App ID`** (`<AUTH_APP_ID>`) printed in the summary. To avoid copying the six deployment target flags, add `--state-file "../relay-target.json"` to the live provisioning command using a new path in an existing directory outside the checkout. Only successful provisioning writes the file; `--plan-only` never writes it. The file contains only the tenant, subscription, resource group, web app, service plan, and storage account identifiers — keep it private and use only a trusted file. Without it, also record **`StorageAccount`** from the plan/summary.

---

## Step A3 — Build and Deploy `twin-relay`

Install dependencies, preview the saved deployment target offline, and check the identifiers before removing `--plan-only` to deploy (conflicting target flags are rejected; deployment options such as `--environment` remain CLI-only):

```bash
cd twin-relay && npm ci && cd ..
node twin-relay/scripts/deploy-external.mjs --state-file "../relay-target.json" --plan-only
```

Alternatively, pass the explicit target flags directly:

```bash
node twin-relay/scripts/deploy-external.mjs \
  --tenant-id "<TENANT_ID>" \
  --subscription-id "<SUBSCRIPTION_ID>" \
  --resource-group "rg-twinx-prod" \
  --web-app-name "contoso-twinx-relay" \
  --service-plan "contoso-twinx-relay-plan" \
  --storage-resource-group "rg-twinx-prod" \
  --storage-account "<STORAGE_ACCOUNT_NAME>"
```

Verify health at `https://contoso-twinx-relay.azurewebsites.net/api/health` and Portal login at `https://contoso-twinx-relay.azurewebsites.net/portal`.

---

## Step A4 — Authorize Initial Bot Creators

By default, only Portal admins listed in `TWIN_ADMINS` can register bots. *(If you are deploying for solo use and your own account is in `--admins`, you can skip this step and register your bot directly in Part B.)* Before inviting other users to run Part B:

1. Sign in to `https://contoso-twinx-relay.azurewebsites.net/portal` as a Portal admin.
2. Open **Admin → Creators** (`/portal/admin/creators`) and add allowed users (exact work email, `*@contoso.example` domain wildcard, or Entra OID), then click **Save**.

---

# Part B — End-User Setup (Per User)

Prerequisites on the end-user workstation: **Node.js 24+** (matching `.node-version`) and **GitHub Copilot CLI** (`@github/copilot`). No Azure CLI (`az`) or Azure subscription is required.

1. Open `https://<your-relay>/portal` in your browser and sign in with your Entra account.
2. Register your personal TwinX bot, then download the **combined bot `.zip`** (one package containing both the local onboarding config `twin-config.json` and the Teams app manifest/icons).
3. Build and start `twin-main` locally from source:

```bash
cd twin-main
npm run setup
node dist/index.js start
```

`npm run setup` (also callable from the repository root) checks Node.js 24+, installs locked dependencies from public npm, builds `twin-main`, and verifies local Copilot CLI sign-in without signing you in or installing a global command. If signed out, run `node dist/index.js login` and retry `node dist/index.js login --check` before starting.

4. Open the local Console at `http://127.0.0.1:7321`, import the downloaded `.zip`, and click **Sign in** (or run `node dist/index.js auth login` from `twin-main/`) to complete native MSAL sign-in.
5. Verify GitHub Copilot CLI sign-in from `twin-main/` with `node dist/index.js login --check` (or run `node dist/index.js login` to authenticate).
6. In Microsoft Teams, go to **Apps → Manage your apps → Upload a custom app** and upload that same `.zip`, then send a message to your bot.

For day-to-day lifecycle management from `twin-main/`, use `node dist/index.js status`, `node dist/index.js stop [--if-idle]`, and `node dist/index.js restart [--if-idle]`.

### Optional: Build once and share a client `.zip` within your organization

If you prefer not to have every employee clone the repository and run a full TypeScript/Vite build, an organization admin can build once and share the resulting `.zip` internally:

```bash
cd twin-main
npm run build
npm run pack:client                  # Cross-platform zip (teammates install prod deps automatically)
# or: npm run pack:client -- --with-deps   # Same OS/arch/Node 24 zip with node_modules included
```

Share `.bundle-out/twin-main-<version>.zip` and its SHA-256 internally. Teammates upgrade offline into a version-isolated directory (`~/.twin/twin-main-<version>/`) while keeping all data under `~/.twin/data/`:

```bash
node dist/index.js upgrade --from ./twin-main-<version>.zip --sha256 <sha256>
```

---

## Day-2 Admin Operations

- **Health & stats:** `curl -sS https://<your-relay>.azurewebsites.net/api/health` and `/api/twin/relay-stats`.
- **Stream logs:** `az webapp log tail -g <resource-group> -n <web-app-name>` (useful filters: `[inbound]`, `[outbound]`, `[ws]`, `[portal]`, `[adapter] onTurnError`).
- **Grant Portal admin access:** Append an email (`alice@contoso.com`), domain wildcard (`*@contoso.com`), or Entra OID to `TWIN_ADMINS`:

```bash
current=$(az webapp config appsettings list -g <resource-group> -n <web-app-name> --query "[?name=='TWIN_ADMINS'].value | [0]" -o tsv)
az webapp config appsettings set -g <resource-group> -n <web-app-name> --settings "TWIN_ADMINS=${current:+$current,}$NEW_ENTRY"
```

- **Inspect the bot registry (OAuth-only):**

```bash
az storage entity query --account-name <storage-account> --table-name registry --auth-mode login \
  --filter "PartitionKey eq 'bot'" --select ownerUpn botAppId status createdAt -o table
```

- **Rotate cookie signing key or force TeamsLayer rebuild:** Cookie signing keys are ephemeral per worker (`TWIN_COOKIE_SECRET` is ignored). Run `az webapp restart -g <resource-group> -n <web-app-name>` to rotate sessions immediately or rebuild the Bot Framework adapter map.
- **Add an extra redirect URI (e.g. local dev):** `az ad app update --id <AUTH_APP_ID> --web-redirect-uris 'https://<your-relay>.azurewebsites.net/portal/auth/callback' 'http://localhost:3978/portal/auth/callback'` (pass all URIs you want to keep).

---

## Optional Services

Core Teams chat requires only `twin-relay`, `twin-main`, `protocol`, and `@microsoft/copilot-sdk` / `@github/copilot`. All optional components below default **OFF** and never block startup or basic turns:

| Component / Integration | How to enable | Behavior when absent / disabled |
|---|---|---|
| **TwinX Peer Service** (`twin-peer-service`) | Deploy via `twin-peer-service/scripts/provision.mjs` & `deploy.mjs`; set `TWIN_PEER_AUDIENCE` + `TWIN_PEER_RELAY_AUDIENCE` on Relay; enable in Relay Admin & Client Console | Peer traffic and Twin Peer Network default **OFF**; single-bot chats and channels operate normally. |
| **TwinX Identity Provider** (`twin-identity-provider`) | Deploy via `twin-identity-provider/scripts/provision.mjs` & `deploy.mjs`; register in Portal Admin > Identities | Not needed for standard single-Relay bot scale; only needed when scaling past single-App-Service UAMI attachment limits. |
| **WorkIQ built-in MCP** (`@microsoft/workiq`) | Per-chat MCP toggle in local Console (defaults **OFF**) | Not injected into Copilot sessions; installed on demand from SHA-512 lockfile only when enabled. |
| **Full Fluent Emoji preset icons** | Run `node twin-relay/scripts/fetch-preset-icons.mjs` | 32 curated icons ship in-repo under `twin-relay/public/preset-icons/`; custom uploads also work out of the box. |
| **Application Insights** | Set `APPLICATIONINSIGHTS_CONNECTION_STRING` on your Azure Relay | No-op when unset; structured stdout logs remain active. Microsoft collects zero telemetry. |

---

## Monitoring, Alerting & Anomaly Detection (Adopter-Owned)

TwinX ships built-in structured logging and optional telemetry hooks, **not** preconfigured production alerting or Microsoft-operated monitoring. Each adopting organization is responsible for configuring anomaly detection, alert routing, and operational escalation within its own Azure subscription and endpoint estate.

### 1. Enabling Cloud Telemetry & Log Collection
- **Application Insights (optional, disabled by default):** Set `APPLICATIONINSIGHTS_CONNECTION_STRING` on the `twin-relay` App Service to export structured console traces, HTTP request/dependency metrics, and non-PII `relay_usage` events (`twin-relay/src/shared/telemetry.ts`). Query strings and fragments are stripped automatically before export (`stripTelemetryQuery()`), and Teams message bodies are never logged or persisted in cloud storage.
- **Azure App Service Diagnostic Settings:** Forward `AppServiceConsoleLogs` and `AppServiceHTTPLogs` from `twin-relay` (and optional `twin-peer-service` / `twin-identity-provider`) to your organization's Log Analytics workspace or SIEM with tenant-defined retention and Azure RBAC.

### 2. Recommended Adopter Alert Rules
Configure Azure Monitor alert rules and Action Groups (email, Teams, PagerDuty, or ITSM escalation) for:
- **Authentication & authorization anomalies:** Spikes in HTTP `401`/`403` on `/api/messages`, `/twin`, or `/portal/*`, and `auth.rejected` / `auth.failed` / `provider.rejected` / `token.rejected` events on optional `twin-identity-provider` / `twin-peer-service`.
- **Abuse & rate-limiting:** Sustained HTTP `429` responses from Relay/Portal/IDP rate limiters.
- **Availability & token-broker faults:** Elevated HTTP `5xx` rates, `token.acquire.failed` events, or sustained WebSocket disconnect spikes.
- **Local workstation telemetry (optional endpoint governance):** `twin-main` writes credential-redacted operational logs locally to `<dataDir>/logs/twin-<YYYYMMDD>.jsonl` (including non-owner risk detections and `ExternalToolPolicy` denials); adopting organizations manage any endpoint EDR/SIEM forwarding under their own device policies.

### 3. Responsibility Boundary
- **TwinX codebase:** Provides structured, sanitized logging/telemetry hooks and rate-limiting/auth rejection signals.
- **Adopting organization:** Owns Azure Monitor / Log Analytics deployment, alert thresholds, alert routing, on-call escalation, and incident investigation inside its tenant.

---

## Estimated Azure Cost

The default core deployment provisioned by `provision-external.mjs` has a small Azure footprint (prices vary by region and agreement; check the [Azure Pricing Calculator](https://azure.microsoft.com/pricing/calculator/) for your region):

| Resource | Default SKU / Tier | Typical Monthly Footprint |
|---|---|---|
| **Core:** Linux App Service Plan (`twin-relay`) | `B1` (Basic) | ~\$13/month (shared across all users on the Relay) |
| **Core:** Azure Storage Account (4 Azure Tables + deployment blobs) | Standard LRS | Typically < \$1/month for team-scale metadata |
| **Core:** Azure Bot resources (one per registered user) | Standard / F0 channel registration | Free for standard Microsoft Teams channel |
| **Core:** Managed Identities & Entra App Registration | Built-in | Free |
| **Optional:** `twin-peer-service` | Dedicated Linux `B1` + Storage Tables | ~\$13–14/month if deployed |
| **Optional:** `twin-identity-provider` | Shared Plan (\$0 incremental) or dedicated `B1` | \$0–\$13/month per group if deployed |
| **Optional:** Application Insights / Log Analytics | Pay-as-you-go ingestion | Metered by GB ingested (off by default) |

> **LLM usage & credit limits:** Model inference runs through each end user's own GitHub Copilot CLI subscription (or BYOK provider), not through `twin-relay`. Bot owners can also configure local monthly AI-credit caps per non-owner caller or external pool in **Console → Access & credits** (see [Access and credits](../twin-relay/handbook/access-and-credits.md)).

---

## Clean Up Resources

To tear down a test or decommissioned deployment cleanly:

1. Delete the core Azure Resource Group (removes the App Service Plan, Web App, Storage Account, Portal UAMI, and all per-user Azure Bot resources & UAMIs inside it):

```bash
az group delete --name "rg-twinx-prod" --yes --no-wait
```

   *(If you deployed optional `twin-peer-service` or `twin-identity-provider` in separate Resource Groups, delete those Resource Groups and their Entra API App Registrations as well.)*

2. Delete the single-tenant Entra App Registration created for Relay/Portal authentication:

```bash
az ad app delete --id "<AUTH_APP_ID>"
```

3. On end-user workstations, remove any local bot data directory (defaults to `<cwd>/data`, e.g. `twin-main/data`, or `TWIN_DATA_ROOT` / `--data-root` for source runs; `~/.twin/data/` and `~/.twin/twin-main-<version>/` for offline `upgrade --from <zip>` installs) and uninstall the custom Teams app in Microsoft Teams.

---

## Troubleshooting

See [Troubleshooting Guide](troubleshooting.md) for Entra/RBAC errors, Teams custom app upload issues, native MSAL/WAM sign-in, and Copilot MXC sandbox diagnostics.

