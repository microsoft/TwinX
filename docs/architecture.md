# TwinX Architecture Overview

**TwinX** is a single-tenant, self-hosted AI assistant bridge for Microsoft Teams backed by the GitHub Copilot SDK and CLI. Each adopting organization deploys its own cloud Gateway/Portal inside its own Microsoft Entra ID tenant and Azure subscription, while every user runs their personal Local Runtime (`twin-main`) on their own workstation. Microsoft does not host or operate a shared TwinX service or cloud message store.

---

## 1. Deployment & Custody Topology

```mermaid
flowchart LR
    subgraph Entry["User Entry Points"]
        Teams["Microsoft Teams<br/>(1:1, Group, Channel)"]
        Browser["Owner Browser<br/>(Portal HTTPS · Local Console 127.0.0.1)"]
    end

    subgraph Cloud["Organization Entra Tenant & Azure Subscription"]
        Gateway["TwinX Gateway & Portal<br/>(twin-relay · Linux App Service)<br/>Bot Management · Message Bridge"]
        Tables["Azure Table Storage<br/>(OAuth-only RBAC · Metadata Only)"]
        IDP["Identity Provider (Optional)<br/>(twin-identity-provider · UAMI Broker)"]
        Peer["Peer Service (Optional)<br/>(twin-peer-service · A2A v1.0)"]
    end

    subgraph Host["User Workstation (Owner-Controlled)"]
        Runtime["Local TwinX Runtime (twin-main)<br/>Inbound Policy · SQLite · Loopback Console"]
        Copilot["GitHub Copilot SDK / CLI<br/>+ OS Sandbox (MXC / Seatbelt / bwrap)<br/>+ Opt-in MCP / Skills"]
    end

    LLM["External Model Provider<br/>(GitHub Copilot or BYOK)"]

    Teams <-->|Bot Framework| Gateway
    Browser <-->|Entra OIDC| Gateway
    Gateway <-->|Entra RBAC| Tables
    Gateway -.->|Optional Token S2S| IDP
    Gateway -.->|Optional Peer S2S| Peer
    Gateway <-->|Outbound WSS /twin · Native MSAL| Runtime
    Browser <-->|Loopback HTTP 127.0.0.1| Runtime
    Runtime <--> Copilot
    Copilot <-->|HTTPS| LLM
```

### Canonical Components & Custody

| Component | Package | Where It Runs | Custody & Responsibilities |
|---|---|---|---|
| **TwinX Gateway & Portal** | `twin-relay` | Organization's Azure App Service | Combines Bot Framework message bridging, WebSocket relay, and self-service Portal. Persists only routing metadata, bot registrations, and admin settings in Azure Tables — **never runs the LLM or stores Teams message bodies**. |
| **Local TwinX Runtime** | `twin-main` | User's workstation | One process per bot. Owns conversation-scoped Copilot SDK sessions, inbound access/tool/credential guardrails, local SQLite state, and the loopback-only Console (`127.0.0.1`). |
| **External Model Provider** | GitHub Copilot / BYOK | External cloud endpoint | Performs LLM inference under the end user's own Copilot subscription or BYOK provider terms. |
| **Identity Provider *(optional)*** | `twin-identity-provider` | Organization's Azure App Service | Holds per-bot Managed Identities when scaling past single-App-Service attachment limits. Acquires Bot Framework tokens for its owning Gateway; never routes messages or handles browser login. |
| **Peer Service *(optional)*** | `twin-peer-service` | Organization's Azure App Service | Scope-bound directory and A2A v1.0 message/task router for Twin-to-Twin collaboration across separate owners' bots. |

---

## 2. End-to-End Message Flows

### Standard User ↔ Bot Turn (6 Logical Hops)

```mermaid
sequenceDiagram
    participant T as Microsoft Teams
    participant G as TwinX Gateway (twin-relay)
    participant R as Local Runtime (twin-main)
    participant M as Model Provider (Copilot / BYOK)

    T->>G: 1. Signed Bot Framework activity
    G->>R: 2. Forward over outbound WSS (/twin)
    Note over R: Credential check · Access allowlist · Tool policy · OS Sandbox
    R->>M: 3. Conversation-scoped Copilot SDK turn
    M-->>R: 4. Model output (after any permitted local tool calls)
    R->>G: 5. Formatted reply over WSS
    G->>T: 6. Deliver via bot's Managed Identity
```

- **Disconnects & Offline Handling:** During brief disconnects, the Gateway holds unacknowledged activities in a bounded, short-lived in-memory buffer for replay on reconnect (not persisted to cloud storage and not preserved across Gateway restarts), while the Local Runtime deduplicates retries. When a bot is offline or disabled, the Gateway returns the admin-configured offline auto-reply.
- **Teams-First Optional Peer Flow:** When optional `twin-peer-service` is enabled and Bot A mentions verified Bot B in a shared chat or channel, Bot A's Gateway **first posts the message to Teams and confirms a real Teams message ID** before forwarding through Peer Service to Bot B's Gateway and Local Runtime. Every inter-bot exchange remains visible to humans in its original Teams thread.

See [`protocol/README.md`](../protocol/README.md) for wire events and delivery guarantees.

---

## 3. Secretless Authentication & Identity Chain

TwinX uses **zero long-lived client secrets** and **zero storage account keys**:

| Hop | Mechanism | Trust Boundary |
|---|---|---|
| **Browser → Portal** | Entra ID OIDC (Auth Code + PKCE) with **Workload Identity Federation** on the Portal Managed Identity | Ephemeral per-process cookie signing, strict browser security headers, same-origin checks, and session-bound CSRF protection. |
| **Local Runtime → Gateway** | Native Microsoft Entra MSAL (Windows WAM or cross-platform browser loopback PKCE with OS-encrypted token cache; in-memory fallback on headless Linux) | Gateway validates Entra JWTs against the tenant's JWKS and binds every WebSocket strictly to the registered bot owner's Entra identity. End users need **no Azure CLI**. |
| **Gateway → Teams** | Per-bot User-Assigned Managed Identity (UAMI) | Mints Bot Framework tokens directly on the Gateway Web App (or via optional `twin-identity-provider`). |
| **Cloud Services → Storage** | Azure Managed Identity + Entra RBAC | Shared-key access is disabled; data-plane table access is OAuth-only. |

---

## 4. Local Workstation Security Boundaries

Fresh `twin-main` installations ship hardened by default:

- **Loopback-Only Console:** Binds strictly to `127.0.0.1` (no cloud HTTP tunnel or embedded Teams Tab), enforces a strict loopback `Host` allowlist across all HTTP methods to block DNS rebinding, applies local API rate limiting, and renders Markdown without unsafe HTML injection.
- **OS-Level Command & MCP Sandbox (Default ON):** Confines shell commands and local stdio MCP servers using **MXC** (Windows), **Seatbelt** (macOS), or **Bubblewrap (`bwrap`)** (Linux), with outbound and host-local tool network access denied by default and ad-hoc bypasses disabled. Unsupported hosts fail closed rather than falling back unsandboxed. See [SECURITY.md](../SECURITY.md#local-execution-scope) for boundaries and limitations.
- **Access, Tool & Credential Guardrails:** Non-owner access defaults to allowlist-only; non-owner tool access defaults to chat-only; recognizable plaintext credentials in incoming Teams text are blocked before model processing and redacted from diagnostic logs.
- **Opt-In Integrations & State Isolation:** WorkIQ MCP is disabled by default and, when enabled per conversation, installs on demand from a SHA-512-verified lockfile. Each bot's local data directory separates portable Portal onboarding config from workstation-specific overrides, SQLite state, and daily logs.

---

## 5. Scaling, Compatibility & Upgrade Boundaries

- **Scaling Model:** One Gateway serves many registered bots with at most one active Local Runtime socket per bot (connection state is process-local; run one active worker per logical Gateway). Each Local Runtime process owns one bot's data directory and multiplexes separate conversation sessions over its shared Copilot CLI runtime. To scale past single-App-Service Managed Identity limits, attach optional `twin-identity-provider` groups in separate Resource Groups.
- **Independent Component Upgrades:** Client software version, onboarding manifest format, and optional Gateway/Runtime capabilities evolve independently so either `twin-relay` or `twin-main` can upgrade first without data migration; unsupported optional features fail closed. See [`protocol/README.md`](../protocol/README.md#versioning-and-upgrade-compatibility).
- **No Remote Self-Update:** Remote binary self-update is disabled in `microsoft/TwinX`. End users upgrade locally either from Git source or offline from an organization-shared `.zip` package with SHA-256 verification.
