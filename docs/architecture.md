# TwinX Architecture Overview

**TwinX** is a single-tenant, self-hosted AI assistant bridge for Microsoft Teams backed by the GitHub Copilot SDK and CLI. Each adopting organization deploys its own Azure Relay and Portal inside its own Microsoft Entra ID tenant and Azure subscription, while every user runs their personal `twin-main` agent locally on their own workstation. Microsoft does not host or operate a shared TwinX service or cloud message store.

---

## 1. System Topology & Deployment Boundary

```mermaid
flowchart LR
    subgraph Tenant["Organization Microsoft Entra Tenant & Azure Subscription"]
        Teams["Microsoft Teams<br/>(1:1, Group, Channel)"]
        BF["Azure Bot Service<br/>(Per-user Bot + UAMI)"]
        Relay["twin-relay & Portal<br/>(Linux App Service · NODE:22-lts)"]
        Tables["Azure Table Storage<br/>(OAuth-only RBAC)"]
        Peer["twin-peer-service<br/>(Optional · A2A v1.0)"]
        IDP["twin-identity-provider<br/>(Optional · UAMI Broker)"]
    end

    subgraph Host["User Workstation (Loopback-only)"]
        Main["twin-main (Node 24+)<br/>Access Control · SQLite · Console (127.0.0.1)"]
        Sandbox["Copilot OS Sandbox<br/>(MXC / Seatbelt / bwrap)"]
        Copilot["GitHub Copilot SDK / CLI<br/>(+ opt-in MCP / Skills)"]
    end

    Teams <-->|Bot Framework| BF
    BF <-->|/api/messages| Relay
    Relay <-->|Entra RBAC| Tables
    Relay -.->|Optional S2S| Peer
    Relay -.->|Optional S2S| IDP
    Relay <-->|WSS /twin · Native MSAL| Main
    Main <--> Copilot
    Copilot --> Sandbox
```

| Boundary | Components | Data & Custody |
|---|---|---|
| **Adopter Cloud (Azure)** | `twin-relay` (Bot Framework bridge, `/twin` Socket.IO relay, `/portal` UI), per-user Azure Bot + UAMI, OAuth-only Azure Table Storage (`registry`, `adminsettings`, `conversationrefs`, `presenceevents`) | Stores routing metadata, bot registrations, and admin settings only — **never persists Teams message bodies or credentials**. |
| **User Workstation** | `twin-main`, loopback Console (`http://127.0.0.1:7321`), local SQLite (`twin.db`), `@microsoft/copilot-sdk` + `@github/copilot` CLI | Owns conversation history, access/tool policies, schedules, logs, and local tool execution. |
| **Model Provider** | GitHub Copilot (or user-configured BYOK provider) | Receives prompts and tool outputs according to the user's own Copilot/BYOK agreement. |

---

## 2. End-to-End Message & WebSocket Data Flows

### Inbound (Teams → Workstation)
1. Microsoft Teams delivers a Bot Framework `Activity` to `POST /api/messages` on `twin-relay` with a JWT whose `aud` is the target bot's App ID.
2. `twin-relay` verifies the JWT against its per-bot connection map, resolves the bot's `CloudAdapter`, records/refreshes the Bot Framework `ConversationReference` in `conversationrefs`, and forwards the `activity` event over the authenticated `/twin` Socket.IO connection to the owner's `twin-main`.
3. `twin-main` runs plaintext credential checks, caller admission (`allowlist` by default), risk detection, and `ExternalToolPolicy`, then dispatches the turn to the conversation's Copilot SDK worker.

### Outbound (Workstation → Teams)
1. `twin-main` emits `sendActivity` (or `updateActivity` / `deleteActivity` / `reactActivity`) correlated by `requestId`.
2. `twin-relay` resolves the bot bound to the authenticated WebSocket (never trusting caller-supplied bot IDs or service URLs), mints a Bot Framework Connector token via the bot's UAMI, calls `adapter.continueConversation`, and returns `sendResult` containing the Teams `messageId`.

### Reliable Delivery & Offline Behavior (`activity-ack-v1`)
- When both Relay and Main advertise `activity-ack-v1`, Relay buffers unacknowledged activities in memory (up to **256 items per bot for 10 minutes**, not across Relay restarts) and replays them when the same bot, owner, and receipt store (`activityStoreId`) reconnect.
- `twin-main` records receipts in `seen_activities` before acknowledging to coalesce retries.
- If a bot is offline or disabled, Relay can return the admin-configured plain-text offline auto-reply without exposing conversation content.

---

## 3. Secretless Authentication & Identity Chain

TwinX uses **zero long-lived client secrets** and **zero storage account keys** across Azure and local endpoints:

| Hop | Mechanism | Enforcement |
|---|---|---|
| **Browser → Portal (`/portal`)** | Entra ID OIDC Auth Code + PKCE using the Portal UAMI's **Workload Identity Federation** (`audience=api://AzureADTokenExchange`) | Process-ephemeral 32-byte CSPRNG session cookie signing (`TWIN_COOKIE_SECRET` ignored), HSTS, CSP `frame-ancestors 'self'`, `Cache-Control: private, no-store`, `Origin` + `Sec-Fetch-Site: same-origin` + session-bound HMAC-SHA256 CSRF (`X-Twin-CSRF` / `_csrf`). |
| **`twin-main` → Relay (`/twin` WSS)** | Native Microsoft Entra MSAL (Windows WAM `ms-appx-web://...` or cross-platform loopback PKCE `http://localhost`, OS-encrypted `PersistenceCachePlugin` with in-memory fallback on headless Linux without `libsecret`) requesting delegated scope `api://<AUTH_APP_ID>/twin.connect` | Relay verifies RS256 JWTs via `jose` remote JWKS against `TWIN_AAD_TENANT_ID` / `TWIN_AAD_AUDIENCE`, enforces `twin.connect`, and binds every socket strictly to the bot's registered `ownerOid`. End users need **no Azure CLI**. |
| **Relay → Teams (Outbound)** | Per-bot User-Assigned Managed Identity (UAMI) | Mints Bot Framework tokens directly on the Relay Web App (or via optional `twin-identity-provider`). |
| **Relay / Optional Services → Azure Tables** | `DefaultAzureCredential` / Managed Identity | Storage account provisioned with `allowSharedKeyAccess=false` and `defaultToOAuthAuthentication=true`; data plane uses `Storage Table Data Contributor` RBAC. |

---

## 4. Local Workstation Security Boundaries

Fresh `twin-main` installs ship hardened by default:

- **Loopback-only Console:** Listens strictly on `127.0.0.1` (default port `7321`, floating upward if occupied), enforces a global `Host` header allowlist (`127.0.0.1`, `localhost`, `[::1]`) across all HTTP methods to block DNS rebinding, applies route-level rate limiting (`express-rate-limit`), and renders Markdown via pure DOM nodes.
- **Copilot OS Command Sandbox (default ON):** Enables `@microsoft/copilot-sdk` OS sandboxing (`enabled: true`, `sandboxMcpServers: true`, `allowBypass: false`) backed by **MXC** on Windows, **Seatbelt** on macOS, and **Bubblewrap (`bwrap`)** on Linux. Sandboxed commands and local stdio MCP servers deny outbound and host-local network connections by default (`allowOutbound: false`, `allowLocalNetwork: false`). Before opening a session, `twin-main` queries `client.rpc.sandbox.getHostSupport()` and fails closed with `SANDBOX_UNAVAILABLE` if the host reports `supported: false` (never retrying unsandboxed). See [SECURITY.md](../SECURITY.md#local-execution-scope) for boundaries.
- **Caller Access, Tool Policy & Credential Guard:** Non-owner access defaults to `allowlist`; `ExternalToolPolicy` defaults to `enabled: true`, `mode: "none"` (Chat only) for non-owners; recognizable plaintext credentials in incoming Teams text/links/commands are blocked before model processing and redacted from logs.
- **Opt-in WorkIQ MCP:** Disabled by default across all conversations. When explicitly enabled per chat, `twin-main` installs `@microsoft/workiq` on demand with `npm ci --ignore-scripts` verified against the SHA-512 integrity hashes in `twin-main/config/workiq-mcp/package-lock.json`.
- **Portable Config vs. Local State Isolation:** Each bot's data directory (`<data-root>/<botAppId>/`) separates portable onboarding settings (`config.json` imported from the Portal `.zip`) from workstation-specific overrides (`local-overrides.json`, allowlist-parsed by `twin-main/src/config.ts`), SQLite state (`twin.db`), and redacted daily JSONL logs (`logs/`).

---

## 5. Optional Extension Services

Both services below are **optional, disabled by default**, and independently deployed only when needed (see [Deployment Guide — Optional Services](deployment.md#optional-services)):

- **`twin-peer-service`** ([README](../twin-peer-service/README.md)): Central Node 24 service enabling scope-bound Twin-to-Twin discovery and A2A v1.0 JSON-RPC message/task routing. Validates Entra app-only RS256 bearer tokens (`jose` JWKS, `idtyp === 'app'`, allowlisted Relay OIDs) and persists only routing/directory metadata in OAuth-only Azure Tables (message/task bodies stay in bounded memory with TTL).
- **`twin-identity-provider`** ([README](../twin-identity-provider/README.md)): Independent UAMI token broker for organizations scaling past single-App-Service UAMI attachment limits. Exposes versioned `/v1/status`, `/v1/token`, and `/v1/activity` endpoints authenticated by the owning Relay's system-assigned identity (Entra v2 `jose` JWT validation) and supports explicit 4-step bot identity migration (`prepare` → `commit` → `finish` / `rollback`).

---

## 6. Protocol & Upgrade Compatibility Boundaries

- **Decoupled wire contracts (`protocol/`):** `auth.version` (client software version), `twin-config.json` v1 (onboarding manifest), and capability negotiation tokens (`activity-ack-v1`, `chat-threads-v1`, `owner-targeted-cards-v1`, `teams-commands`) evolve independently. Either `twin-relay` or `twin-main` can upgrade first with zero schema migration; missing capabilities fail closed (`RELAY_UPGRADE_REQUIRED`) rather than silently changing audience or behavior. See [`protocol/README.md`](../protocol/README.md) for the full event table and mixed-version matrix.
- **Source-only & offline upgrades (no remote self-update):** In `microsoft/TwinX`, remote self-update is disabled (`isSelfUpdateDisabled() === true`). End users upgrade locally either from Git source (`git pull --ff-only && npm run setup`) or offline from an admin-packed `.zip` (`npm run pack:client` → `node dist/index.js upgrade --from <local-zip> --sha256 <hash>`).
