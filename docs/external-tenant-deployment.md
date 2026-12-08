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
- **Each Employee (Part B — per user):** Signs in to your Portal in a browser to register their personal TwinX bot, downloads `twin-bundle.zip` and the Teams `.zip`, runs `twin-main` locally, signs in via native MSAL (no Azure CLI or Azure subscription needed), and installs the `.zip` in Teams.

---

## Prerequisites

### Organization & Cloud (Admin)
- **Microsoft Entra ID tenant** (Global Commercial Cloud) with **Microsoft 365 / Microsoft Teams** licenses.
- **Azure subscription** attached to that **same Entra tenant** with quota for at least 1 Linux App Service Plan (`B1` or higher).
- **One-time admin roles:**
  - **Azure:** `Owner` (or `Contributor` + `User Access Administrator`) on the target subscription or resource group.
  - **Entra ID:** `Application Administrator` or `Cloud Application Administrator`.
  - **Teams:** `Teams Administrator` or `Global Administrator` (to allow custom app upload).
- **Admin workstation:** Node.js 24+ and Azure CLI (`az`).

### End-User Workstation
- **Node.js 24+** and **GitHub Copilot CLI** (`@github/copilot`, signed in with the user's GitHub Copilot subscription or BYOK provider).
- **No Azure CLI (`az`) or Azure subscription is required** for end users — `twin-main` authenticates directly via native MSAL (Windows WAM / cross-platform browser loopback PKCE with OS-encrypted persistent cache).

---

# Part A — Organization Admin Setup (Once per Org)

## Step A1 — Enable Teams Custom App Upload

Sign in to [Teams Admin Center](https://admin.teams.microsoft.com) as your tenant's Teams or Global Admin:
1. Go to **Teams apps → Setup policies → Global (Org-wide default)**.
2. Set **Upload custom apps** to **On** and click **Save**.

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
- **Resource Group** and **Portal UAMI** (`<web-app-name>-portal-id`), granted `Contributor` on the RG so the Portal can provision per-user Azure Bot resources automatically.
- **Linux App Service Plan** (`B1` default) + **Web App** (`NODE:22-lts`, HTTPS-only, TLS 1.2+, FTPS disabled) with both **System-Assigned Identity** and the **Portal UAMI**.
- **OAuth-only Storage Account** (`allowSharedKeyAccess=false`, `defaultToOAuthAuthentication=true`) + 4 Azure Tables (`registry`, `adminsettings`, `conversationrefs`, `presenceevents`) via AAD RBAC.
- **Single-tenant Entra App Registration** (`AzureADMyOrg`, `<web-app-name>-auth`):
  - Exposes `api://<AUTH_APP_ID>` with delegated scope `twin.connect`.
  - Configures Public Client redirect URIs (`ms-appx-web://Microsoft.AAD.BrokerPlugin/<AUTH_APP_ID>` for Windows WAM and `http://localhost` for cross-platform browser loopback PKCE).
  - Configures a **Workload Identity Federation** credential trusting the Portal UAMI (`audience=api://AzureADTokenExchange`) — **zero client secrets**.
- **Web App Settings** enabling `TWIN_WAM_OIDC_ENABLED=true` and ephemeral CSPRNG cookie signing (no stored signing secret).

Record the **`Auth App ID`** (`<AUTH_APP_ID>`) and **`StorageAccount`** printed in the summary.

---

## Step A3 — Build and Deploy `twin-relay`

```bash
cd twin-relay && npm ci && cd ..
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

# Part B — End-User Setup (Per User)

1. Open `https://<your-relay>/portal` in your browser and sign in with your Entra account.
2. Register your personal TwinX bot, then download **`twin-bundle.zip`** (local config) and the **Teams app `.zip`**.
3. Build and start `twin-main` locally from source:

```bash
cd twin-main
npm ci
npm run build
node dist/index.js start
```

4. Open the local Console at `http://127.0.0.1:7321`, drop `twin-bundle.zip`, and click **Sign in** (or run `node dist/index.js auth login`) to complete native MSAL sign-in.
5. In Microsoft Teams, go to **Apps → Manage your apps → Upload a custom app** and upload your Teams app `.zip`, then send a message to your bot.

---

## Optional Services

See [Optional Integrations](optional-integrations.md) for deploying optional **TwinX Peer Service** (`twin-peer-service/scripts/provision.mjs` & `deploy.mjs`) and **TwinX Identity Provider** (`twin-identity-provider/scripts/provision.mjs` & `deploy.mjs`), or fetching the full Fluent Emoji icon set (`node twin-relay/scripts/fetch-preset-icons.mjs`).
