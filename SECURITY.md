<!-- BEGIN MICROSOFT SECURITY.MD V1.0.0 BLOCK -->

## Security

Microsoft takes the security of our software products and services seriously, which
includes all source code repositories in our GitHub organizations.

**Please do not report security vulnerabilities through public GitHub issues.**

For security reporting information, locations, contact information, and policies,
please review the latest guidance for Microsoft repositories at
[https://aka.ms/SECURITY.md](https://aka.ms/SECURITY.md).

<!-- END MICROSOFT SECURITY.MD BLOCK -->

## Project-Specific Security & Responsible AI Notes (TwinX)

### Self-Hosted Deployment Boundary

TwinX (`microsoft/TwinX`) is open-source software designed for **single-tenant, self-hosted deployment** inside each adopting organization's own Microsoft Entra tenant, Azure subscription, and owner-controlled local host. Microsoft does not operate a shared multi-tenant hosted TwinX service for external organizations.

- **Configuration and tenant incidents:** Issues caused by local host compromise, misconfigured Azure RBAC/Entra permissions, third-party MCP servers, third-party harnesses, or third-party model endpoints in an adopter's own deployment are the responsibility of that deploying organization.
- **Keep reports sanitized:** Never include Entra tenant secrets, access tokens, local SQLite databases, private Teams transcripts, or personal user data in public GitHub issues or pull requests.

### Reporting AI Safety and Authorization Bypass Issues

- **Exploitable security or authorization bypasses** (for example, cross-tenant message routing bypasses, owner/non-owner identity spoofing, peer-receipt forgery, credential leakage in logs/diagnostics, or prompt-injection exploits that bypass enforced host/tool authorization boundaries) should be reported privately through **MSRC** at [https://msrc.microsoft.com/create-report](https://msrc.microsoft.com/create-report).
- **Non-security Responsible AI or model-behavior feedback** (for example, inaccurate outputs, documentation gaps, or guardrail suggestions that do not expose a vulnerability or private data) may be filed as a GitHub issue in this repository with sanitized reproduction steps.

### Maintainer Vulnerability Response & Coordinated Disclosure

Repository maintainers (`.github/CODEOWNERS`) handle vulnerabilities reported in the TwinX source code through the following workflow, kept strictly separate from adopter-owned incident containment:

1. **Intake & Triage:** Private reports submitted through MSRC (or GitHub Security Advisories when enabled) are routed to repository maintainers for initial triage, severity assessment, and scope confirmation (target initial maintainer acknowledgement within **3 business days** of MSRC referral).
2. **Coordinated Fix & Verification:** Confirmed vulnerabilities are fixed in a private working branch or GitHub Security Advisory temporary private fork with regression tests. Fixes require independent non-author `.github/CODEOWNERS` review and passing `CI`, `CodeQL`, and `Security Scan (MSDO)` checks under `microsoft-production-ruleset`.
3. **Adopter Notification & Release:** Once merged to `main`, maintainers coordinate disclosure with MSRC and publish a GitHub Security Advisory / release summary describing affected commits, impact, and upgrade guidance (pull updated source, rebuild, and redeploy).
4. **Maintainer vs. Adopter Incident Boundary:** Maintainers investigate and patch defects in the `microsoft/TwinX` source code and publish advisories. Adopting organizations remain solely responsible for containing incidents, rotating tokens, auditing logs, and applying source updates inside their own Entra tenant, Azure subscription, and user endpoints.

### Automated Security Scanning Triage & Remediation Targets

Every pull request and push to `main` runs pinned-SHA **CodeQL**, **Microsoft Security DevOps (Trivy SCA + Secret Scanning)**, **GitHub Secret Scanning with Push Protection**, and **Dependabot**.

- **Routing & Triage:** Pull-request checks block merges on new actionable findings. Post-merge alerts (newly published CVEs or advisories) surface in the repository **Security** tab and automated Dependabot PRs, which maintainers review at least **weekly** and track via GitHub issues or private advisories until resolved.
- **Target Remediation Deadlines (by severity):**
  - **Critical:** Triage within **2 business days**; target fix merged within **7 days** (blocks public releases).
  - **High:** Triage within **5 business days**; target fix merged within **30 days**.
  - **Medium:** Target fix merged within **90 days**.
  - **Low:** Triaged and addressed during routine maintenance cycles.
- **Exceptions & False Positives:** Actionable findings are fixed rather than suppressed via inline disables; any documented false positive or accepted risk is reviewed by a non-author `.github/CODEOWNERS` maintainer with recorded rationale.

### Credentials in Teams messages

By default, the TwinX client blocks high-confidence plaintext credentials in incoming Teams text, quoted previews, links and command arguments before model processing. It logs the category, not the value, and skips raw activity capture for blocked messages. This does not remove the original from Teams or inspect files and images. Use organization-wide DLP such as Microsoft Purview for Teams to cover custom or proprietary secret formats.

### Optional WorkIQ access

WorkIQ is off by default. Enabling it exposes only selected tools for that chat or channel, defaulting to read and discovery. Writes, recipes, license acceptance and debug links require explicit selection. The non-owner tool policy still applies.

The client installs WorkIQ only on demand under the bot's `mcp-workiq` directory. `npm ci --ignore-scripts` verifies the package against the SHA-512 integrity in `twin-main/config/workiq-mcp/package-lock.json` before local execution. Dependabot and the repository-wide Trivy scan cover this separate lockfile. `TWIN_NPM_REGISTRY` can select a registry without changing the expected integrity.

### Ambient configuration discovery

Ambient Copilot configuration discovery (`enableConfigDiscovery`) defaults to **`false`** (matching `@microsoft/copilot-sdk`). Fresh sessions do not automatically load user-global `~/.copilot/` MCP servers, plugins, or skills, nor workspace-scoped `.mcp.json`, `.vscode/mcp.json`, or `.github/` instructions, skills, agents, or hooks.

TwinX built-in tools, bundled and explicitly configured `skillDirectories` / `instructionDirectories`, and per-conversation opted-in built-in MCP servers (such as WorkIQ) continue to work with `enableConfigDiscovery: false`.

Owners who intentionally want to inherit `~/.copilot/` MCPs/plugins, workspace configs, or GitHub Copilot Connectors can explicitly opt in by setting **Config discovery** (`enableConfigDiscovery: true`) under **Console > System Prompt > main agent (Default Twin) > Main session settings > Scope & discovery** (or in `twin-main/agents/main/default.md`) and restarting Copilot. Avoid enabling `enableConfigDiscovery` when `workspaceDir` points to an untrusted or cloned repository, or when privileged personal MCP servers in `~/.copilot/` should not be exposed to shared Teams conversations.

### Optional GitHub Copilot Connectors and MCP OAuth storage

GitHub Copilot Connectors (`MANAGED_MCP_SERVERS`) are **off by default across all conversations, including verified Owner 1:1 chats**. Enabling Connectors requires explicit per-conversation opt-in (`copilotConnectorsEnabled: true` via Console or `PATCH /api/twin/conversations/:id`) and **Config discovery** (`enableConfigDiscovery: true`) in the default Copilot profile. When WorkIQ is disabled or locally configured, any projected cloud `workiqmcp` Connector remains suppressed fail-closed.

TwinX never auto-enables persistent MCP OAuth token storage (`oauthTokenStorage: 'persistent'`); sessions keep the Copilot SDK's default `'in-memory'` token storage.

### Optional Twin-to-Twin Peer collaboration

Twin-to-Twin Peer collaboration is **off by default** in open-source TwinX across independent Relay and client gates:

- **Relay backend & UI/eligibility gates (`TWIN_PEER_AUDIENCE` / `TWIN_PEER_ENABLED`):** When `TWIN_PEER_AUDIENCE` and `TWIN_PEER_RELAY_AUDIENCE` are unset (default self-hosted deployment), the Relay does not instantiate `PeerRelayService` or mount `/peer/*` A2A routes at all. Separately, `TWIN_PEER_ENABLED` strictly requires lowercase `'true'` (defaults to `false`) to expose Peer Network UI and eligibility: when `false`, the Portal hides the Network tab (`404`), `/portal/peer/join` returns `404`, `POST /portal/network/bots/:botAppId/reception` returns `403`, and WebSocket eligibility returns `eligible: false`.
- **Client switch (`twinPeerNetwork`) and experimental Peer 2.0:** Even when enabled on the Relay, the local client switch (`Settings > Tools & collaboration > Twin Peer Network`) defaults to **off**; account eligibility and reconnects do not auto-enable it. When enabled, Peer 1.0 (explicit `@mention` in shared Teams chats/channels) is the default, while `twinPeerV2` collaboration sub-threads remain a separate experimental opt-in defaulting to `false`.
- **Independent receiver consent and admin kill switches:** Each bot owner independently controls **Accept Peer messages** in the Portal. Relay administrators can disable Peer messaging globally (`peerMessagesEnabled`) or block send/receive per bot (`adminPeerSendEnabled` / `adminPeerReceiveEnabled`) live without restarting the Relay.
- **Permission and conversation isolation:** Every inbound Peer message enters the receiving bot as non-owner `source: 'bot'` (enforced by `ExternalToolGate` in `twin-main/src/agent/external-tool-gate.ts` and access-control rules); a Peer message never grants human-owner authorization or inherits the sender owner's permissions. `twin-peer-service` verifies that both sender and recipient participate in the exact Teams chat or channel before routing and rejects self-loops (`senderBotId === targetBotId`). The TwinX client requires an owner-authored Teams turn for `start_task` and disables `create_session` in Peer 2.0 child sessions.
- **Loop and spam containment (rate limiting):** Peer forwarding defaults to **60 text messages per bot, per thread/chat, per rolling hour** (`DEFAULT_PEER_MESSAGE_RATE_LIMIT_PER_HOUR = 60`; multiple bot mentions in one reply count once). Because the quota is enforced per sender bot, the default quota for originating messages in a thread scales with the number of active sender bots (`60 × N`/hr, separate from multi-mention recipient deliveries); Relay administrators in multi-bot channels can lower or adjust the per-bot threshold live in **Admin > Settings > Twin Peer messages** without restart. Over-limit messages remain visible in Teams, Peer forwarding pauses immediately, and a single system notice reports the earliest UTC resume time (at most once per bot/conversation per hour). Note that per-window counters are held in Relay process memory and reset on Relay restart, and ordinary `@mention` chains do not enforce a hard hop counter beyond the rate limit and permission boundaries above.

### Local Execution Scope

The TwinX local client (`twin-main`) executes AI-assisted tools inside the bot owner's local workstation environment and enables GitHub Copilot SDK native OS-level command and local stdio MCP sandboxing **by default** on supported hosts (`twin-main/src/agent/sandbox.ts`: `enabled: true`, `sandboxMcpServers: true`, `addCurrentWorkingDirectory: true`, `allowTempStorage: true`, `allowBypass: false`):

- **OS-level confinement on supported hosts:** Copilot sandboxing uses **Microsoft Execution Containers (MXC)** on Windows (`BaseContainer` / `ProcessContainer`), **Seatbelt** on macOS, and **Bubblewrap (`bwrap`)** on Linux to confine shell commands and locally spawned stdio MCP servers. It supports an opt-in credential-masking proxy (`credentials.envVars`, substituting sentinels only over HTTPS to configured `injectHosts`).
- **Network defaults:** Sandboxed commands and local stdio MCP servers deny outbound and host-local connections by default (`allowOutbound: false`, `allowLocalNetwork: false`). [Opt in under `sandbox.userPolicy.network`](twin-relay/handbook/security-and-privacy.md#restrict-network-access-for-tools) only where required. [Configure workstation and Azure firewalls](docs/deployment.md#plan-outbound-access) separately for the `twin-main` host process and Relay.
- **Host support:** With sandboxing enabled, `twin-main` checks `client.rpc.sandbox.getHostSupport()` before creating or resuming a session. If Copilot reports `supported: false`, TwinX stops with `SANDBOX_UNAVAILABLE` before sending the message to the model. It never retries without the sandbox. If the check is missing or throws, TwinX passes the enabled policy to Copilot by default; set `sandbox.failIfUnavailable: true` in `local-overrides.json` to reject those sessions too. Partial capability gaps on supported hosts produce warnings.
- **Experimental status and boundaries:** Copilot SDK `SandboxConfig` is currently `@experimental`. Built-in file edits apply policy on a best-effort basis, and remote HTTP/SSE MCP servers hosted outside the local machine are not confined by the local OS sandbox. If sandboxing is explicitly disabled (`{ "sandbox": { "enabled": false } }`), tools can run with the bot owner's local permissions. Application-level tool allowlists alone are **not** an operating-system or network sandbox.
- **Hardening and enterprise managed policy:** Ad-hoc sandbox bypass requests remain disabled by default (`allowBypass: false`), and enterprise managed policy floors enforced by the Copilot runtime always take precedence.
