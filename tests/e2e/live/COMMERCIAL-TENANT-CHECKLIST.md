# External Commercial Tenant Clean-Room Verification Checklist (Tier 3b)

Use this checklist before major public releases or after changes to
`twin-relay/scripts/provision-external.mjs`, `deploy-external.mjs`, Entra auth,
or Teams packaging. Never commit real tenant IDs, subscription IDs, or bot IDs
into this repository.

## Prerequisites

- An isolated commercial Microsoft Entra tenant and Azure subscription (separate
  from corporate/internal developer tenants).
- A clean test user with permission to create Entra App Registrations, Azure
  Resources, and sideload custom Teams apps.
- `az login` signed in to the target tenant (browser redirect flow; never
  `--use-device-code`).

## Verification steps

1. **Dry-run and provision from scratch**
   ```bash
   node twin-relay/scripts/provision-external.mjs \
     --tenant-id <tenant-guid> \
     --subscription-id <subscription-guid> \
     --region <region> \
     --resource-group <rg-name> \
     --web-app-name <web-app-name> \
     --admins <owner-upn> \
     --plan-only
   ```
   Review the plan, then run without `--plan-only` and confirm:
   - Single-tenant Entra App Registration created with **0 client secrets** (WIF only).
   - Both WAM (`ms-appx-web://...`) and cross-platform loopback PKCE (`http://localhost`) public-client redirect URIs registered without tenant-policy errors.
   - Storage Account has `allowSharedKeyAccess=false` and `defaultToOAuthAuthentication=true`.

2. **Deploy Relay and run automated live probes**
   ```bash
   node twin-relay/scripts/deploy-external.mjs \
     --tenant-id <tenant-guid> \
     --subscription-id <subscription-guid> \
     --resource-group <rg-name> \
     --web-app-name <web-app-name> \
     --service-plan <plan-name> \
     --storage-account <storage-name>

   node tests/e2e/live/relay-probe.mjs \
     --relay https://<web-app-name>.azurewebsites.net \
     --tenant <tenant-guid> \
     --rg <rg-name> \
     --subscription <subscription-guid>
   ```
   Confirm all 5 checks pass (`live.health`, `live.portal-oidc`, `live.wam-endpoint`, `live.ws-negative-auth`, `live.rg-posture`).

3. **Portal registration, ZIP download, and native MSAL onboarding**
   - Sign in to `https://<web-app-name>.azurewebsites.net/portal`, register a test bot, and download the combined Teams + config ZIP.
   - Verify `manifest.json` has no `staticTabs`.
   - On Windows (WAM) and macOS/Linux (loopback PKCE `http://localhost`), launch `twin-main` in a clean temp data directory **without `az login`**, onboard the ZIP, and confirm `/api/status` reports `relayConnected: true` and `authPath: "broker"`.

4. **Teams sideload and first conversation**
   - Upload the ZIP in Teams (**Apps -> Manage your apps -> Upload a custom app**) and install to the test user's 1:1 chat or approved test channel.
   - Send `/help` (verify private reply with OSS command list) and a normal message (verify round-trip reply).
   - Optionally run `node tests/e2e/live/teams-e2e.mjs --profile <local-profile.json> --new-thread "Clean-room E2E"`.

5. **Teardown**
   - Stop the local `twin-main` process and remove temporary data directories.
   - Delete or retain the test Resource Group and Entra App Registration according to your organization's cleanup policy.
