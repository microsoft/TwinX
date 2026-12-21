# Troubleshooting Guide

This guide covers common issues when deploying `twin-relay` in your Entra tenant/Azure subscription or running `twin-main` on a user workstation. For day-to-day user diagnostics inside Teams and the local Console, also see the [Handbook Troubleshooting chapter](../twin-relay/handbook/troubleshooting.md).

---

## 1. Azure & Entra Provisioning (`provision-external.mjs`)

### Insufficient permissions during provisioning
- **Symptom:** `AuthorizationFailed` or `403 Forbidden` when creating role assignments, App Registrations, or Federated Identity Credentials.
- **Cause:** Provisioning requires one-time Azure `Owner` (or `Contributor` + `User Access Administrator`) on the target subscription/RG, and Entra `Application Administrator` or `Cloud Application Administrator`.
- **Fix:** Confirm your active `az login` tenant and account with `az account show`, verify role assignments, and rerun `provision-external.mjs` (the script is idempotent; preview first with `--plan-only`).

### `MissingSubscriptionRegistration` on a fresh Azure subscription
- **Symptom:** Provisioning or Portal bot creation fails with `The subscription is not registered to use namespace 'Microsoft.BotService'` (or `Microsoft.Web` / `Microsoft.Storage` / `Microsoft.ManagedIdentity`).
- **Cause:** Newly created Azure subscriptions do not have all required resource providers registered by default.
- **Fix:** `provision-external.mjs` checks and registers the four required providers automatically when run with subscription-level permissions. If you are provisioning with Resource Group–scoped access only, ask a subscription `Owner` or `Contributor` to run:
  ```bash
  az provider register --namespace Microsoft.ManagedIdentity --wait
  az provider register --namespace Microsoft.Web --wait
  az provider register --namespace Microsoft.Storage --wait
  az provider register --namespace Microsoft.BotService --wait
  ```

### App Service Plan `B1` quota is 0 in the chosen region
- **Symptom:** `az appservice plan create` fails with `SubscriptionIsOverQuotaForSku` or `Basic VMs quota is 0` on a new or trial Azure subscription.
- **Cause:** Fresh Azure subscriptions often start with zero Basic (`B1`) App Service quota in high-demand regions (such as `eastus2`).
- **Fix:** Re-run `provision-external.mjs` with a different `--region` (for example `westus2`, `eastus`, `westeurope`, or `southeastasia`), or request a Basic (`B1`) App Service quota increase in **Azure Portal → Quotas**.

### Storage Table access denied on Relay startup
- **Symptom:** `403` / `AuthorizationPermissionMismatch` on `registry`, `adminsettings`, or `conversationrefs`.
- **Cause:** TwinX enforces OAuth-only Azure Storage (`allowSharedKeyAccess=false`, `defaultToOAuthAuthentication=true`). RBAC propagation for `Storage Table Data Contributor` on the Web App's System-Assigned Managed Identity can take several minutes on a fresh deployment.
- **Fix:** Wait 2–5 minutes after provisioning and confirm the Web App's System-Assigned Identity holds `Storage Table Data Contributor` on the storage account.

### Managed bot retirement stops with Azure `04606`
- **Cause:** App Service could not access a managed identity during a site identity PATCH.
- **Fix:** Leave the bot in `deprovisioning` (do not repeat the PATCH or reset status). Match the bot ID and UTC timestamp in Relay and Azure Activity logs (`Microsoft.Web/sites/write`, HTTP 400, code `04606`), inspect bindings via `az webapp identity show --ids <site-resource-id>`, detach only confirmed stale bindings, verify Relay health, and have the owner re-confirm **Permanently deprovision** once.

---

## 2. Teams App Upload & Bot Messaging

### "Upload a custom app" option is missing in Microsoft Teams
- **Symptom:** End users cannot upload their downloaded Teams app `.zip`.
- **Fix:** A Teams Administrator or Global Administrator must enable **Upload custom apps** under [Teams Admin Center](https://admin.teams.microsoft.com) → **Teams apps → Setup policies → Global (Org-wide default)**. Policy changes can take up to a few hours to propagate in Teams.

### Portal login fails with `AADSTS50011: reply URL does not match`
- **Cause:** The Entra Auth App registration is missing `https://<your-relay>.azurewebsites.net/portal/auth/callback` under **Web** redirect URIs, or `TWIN_PUBLIC_BASE_URL` does not match the actual Web App hostname.
- **Fix:** Verify `TWIN_PUBLIC_BASE_URL` in App Service configuration and confirm the exact callback URL is registered on the Entra Auth App.

### Teams says the bot "is unable to respond"
- **Fix:**
  1. Check `https://<your-relay>.azurewebsites.net/api/health` returns HTTP 200.
  2. Tail Relay logs with `az webapp log tail -g <resource-group> -n <web-app-name>` and filter for `[inbound]` / `[outbound]` / `[ws]`. (For a brand-new bot, UAMI propagation to IMDS can take ~60s; wait 1 minute and retry.)
  3. Confirm `twin-main` is running and connected in the local Console (`http://127.0.0.1:7321`).

### `/api/messages` returns 401 for a known bot
- **Cause:** The relay's `TeamsLayer` does not have the bot in its connections map (deprovisioned or pending rebuild).
- **Fix:** Check the `registry` table `status` column and run `az webapp restart -g <resource-group> -n <web-app-name>` if needed.

### Teams inbound silent after an endpoint migration (outbound still works)
- **Cause:** `az bot update --endpoint` updates `properties.endpoint`, but the Microsoft Teams channel can retain a stale endpoint binding.
- **Fix:** Re-provision the Teams channel server-side (no Teams app re-import needed) and verify inbound delivery with a real Teams message:

```bash
az bot msteams delete -n <bot> -g <rg>
az bot msteams create -n <bot> -g <rg>
az bot update -n <bot> -g <rg> --endpoint https://<your-relay>.azurewebsites.net/api/messages
```

*(Note: re-installing a Teams app package can also rotate a personal chat's `a:1…` conversation ID and `29:…` user MRI.)*

---

## 3. Native MSAL Sign-In (`twin-main`)

### End-user sign-in fails or prompts repeatedly
- **Verify:** End users do **not** need Azure CLI (`az`). Run `node dist/index.js auth login` (or click **Sign in** in the local Console) and confirm the signed-in Entra account matches `ownerOid` in your downloaded bot `.zip`.
- **Redirect URIs:** Ensure the Entra Auth App has Public Client redirect URIs configured for both Windows WAM (`ms-appx-web://Microsoft.AAD.BrokerPlugin/<AUTH_APP_ID>`) and cross-platform browser loopback PKCE (`http://localhost`).

### Headless Linux `libsecret-1.so.0` warning
- **Symptom:** Log warning that `@azure/msal-node-extensions` could not load `libsecret-1.so.0`.
- **Behavior:** `twin-main` automatically falls back to an in-memory MSAL token cache so sign-in still succeeds, though tokens are not persisted across process restarts unless `libsecret` is installed on the host.

### WebSocket rejected with `INVALID_TOKEN` or `NOT_OWNER`
- **Cause:** The signed-in Entra account does not match the bot's `ownerOid`, the Entra tenant differs from `TWIN_AAD_TENANT_ID`, or the delegated scope `api://<AUTH_APP_ID>/twin.connect` was not granted.
- **Fix:** Re-download your bot `.zip` from the Portal while signed in as the bot owner, re-import it, and sign in again with `node dist/index.js auth login`.

---

## 4. Copilot CLI & MXC Sandbox Diagnostics

### `SANDBOX_UNAVAILABLE` or degraded sandbox warning
TwinX checks host support before creating or resuming a session when sandboxing is enabled (the default). If chat shows only a session startup error, check the local client logs for `SANDBOX_UNAVAILABLE` and the host diagnostic.

- **Unsupported host (`supported: false`):** TwinX blocks the message even with `failIfUnavailable: false`. Restore the required backend (MXC on Windows, Seatbelt on macOS, or `bwrap` on Linux) or use a supported host, then resend the message. TwinX never retries without the sandbox.
- **Check missing or failed:** Verify the Copilot runtime supports `client.rpc.sandbox.getHostSupport()`. By default TwinX logs a warning and passes the enabled sandbox policy to Copilot. With `"sandbox": { "failIfUnavailable": true }` in `<bot-data-dir>/local-overrides.json`, the session is blocked until the check succeeds.
- **Partial support:** The sandbox stays enabled. Review the missing capabilities in the logs and install the prerequisites for any features your policy requires.

### Copilot CLI not authenticated
- **Symptom:** Local agent starts and connects to Relay, but turns fail with Copilot authentication errors.
- **Fix:** Run `node dist/index.js login --check` inside `twin-main/`. If not signed in, run `node dist/index.js login` to authenticate GitHub Copilot CLI (this is separate from Relay Entra sign-in `node dist/index.js auth login`).

---

## 5. Local Console Connectivity

### Console returns HTTP 403 or cannot be reached remotely
- **Expected behavior:** The local Console binds strictly to `127.0.0.1` (default port `7321`, floating upward if occupied) and enforces a global `Host` header allowlist (`127.0.0.1`, `localhost`, `[::1]`) to block DNS rebinding. Always open it locally via `http://127.0.0.1:<port>`.
- Check the actual bound port and status with:

```bash
cd twin-main
node dist/index.js status
```
