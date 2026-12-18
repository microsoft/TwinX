# Core vs. Optional Components

The basic **Teams ↔ Azure Relay/Portal ↔ local `twin-main` ↔ Copilot CLI/SDK** path requires only the core components below. Optional services and integrations are disabled or unconfigured by default and never block startup, bot registration, or basic conversation turns.

## Core components (required)

| Component | Role |
|---|---|
| `twin-relay` | Single-tenant Bot Framework bridge, WebSocket relay (`/twin`), native MSAL OIDC session exchange (`/api/auth/wam/*`), and Portal (`/portal`) |
| `twin-main` | Local per-user agent service, loopback Console UI (`http://127.0.0.1:7321`), and local SQLite state |
| `protocol` | Shared TypeScript `.d.ts` wire and onboarding contract definitions |
| `@microsoft/copilot-sdk` + `@github/copilot` CLI | Local Copilot agent runtime (GitHub Copilot subscription or BYOK provider) |

## Optional components & integrations

| Component / Integration | How to enable | Behavior when absent / disabled |
|---|---|---|
| **TwinX Peer Service** (`twin-peer-service`) | Deploy via `twin-peer-service/scripts/provision.mjs` & `deploy.mjs`; set `TWIN_PEER_AUDIENCE` + `TWIN_PEER_RELAY_AUDIENCE` on Relay; explicitly enable Peer traffic in Relay Admin and Twin Peer Network in the Client Console | Relay Peer traffic and the Client's Twin Peer Network default **OFF**, even for eligible accounts. Single-bot chats and channels operate normally. |
| **TwinX Identity Provider** (`twin-identity-provider`) | Deploy via `twin-identity-provider/scripts/provision.mjs` & `deploy.mjs`; register in Portal Admin > Identities | Not required for core Relay auth or standard single-Relay bot scale; only needed when scaling past single-App-Service UAMI attachment limits. |
| **WorkIQ built-in MCP** (`@microsoft/workiq`) | Per-chat MCP toggle in local Console (defaults **OFF**) | Not injected into Copilot sessions; no M365 WorkIQ dependency on basic turns. |
| **Full Fluent Emoji preset icon pack** | Run `node twin-relay/scripts/fetch-preset-icons.mjs` | 32 curated icons ship in-repo under `twin-relay/public/preset-icons/`; custom image uploads also work out of the box. |
| **Application Insights** | Set `APPLICATIONINSIGHTS_CONNECTION_STRING` on your own Azure Relay | No-op when unset; structured stdout logs remain active. Microsoft collects zero telemetry from TwinX. |
