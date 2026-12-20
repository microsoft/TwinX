# Responsible AI Transparency FAQs

## What is TwinX?

TwinX is an open-source, single-tenant, self-hosted AI assistant bridge for Microsoft Teams backed by the GitHub Copilot SDK and CLI. Each adopting organization deploys its own Azure Relay and Portal (`twin-relay`) inside its own Microsoft Entra ID tenant and Azure subscription, while each user runs their personal agent runtime (`twin-main`) locally on their own workstation.

Microsoft does not host or operate a shared multi-tenant TwinX cloud service for external organizations.

## What can TwinX do?

TwinX enables an organization's users to interact with a personal Copilot-powered assistant from Microsoft Teams:

- **Teams 1:1, group chat, and channel conversations:** Route authorized Teams messages through the organization's self-hosted Relay to the owner's local `twin-main` agent.
- **Local tool and MCP execution:** Run GitHub Copilot CLI tools, skills, and opt-in MCP servers inside the owner's workstation environment, with OS-level command sandboxing (MXC / Seatbelt / Bubblewrap) enabled by default on supported hosts.
- **Access control and guardrails:** Restrict non-owner participation via per-conversation allowlists (`allowlist` by default), `ExternalToolPolicy` (default `mode: "none"` for non-owners), outbound AI reply review (enabled by default with automatic retry; owner-configurable), working-hours gating, and non-owner risk detection.
- **Optional Peer A2A collaboration:** Optionally connect multiple bots in the same organization via the self-hosted `twin-peer-service`.

## What are TwinX's intended uses?

- Assisting an individual knowledge worker or developer through Microsoft Teams while keeping execution, workspace context, and conversation history under the adopting organization's own tenant and workstation boundaries.
- Allowing vetted colleagues in a group chat or channel to collaborate with an owner's assistant within explicit owner-configured access and tool policies.

## What uses are out of scope or unsupported?

- **Multi-tenant SaaS hosting:** TwinX is designed for single-tenant self-deployment, not cross-customer shared hosting.
- **Autonomous high-stakes decision making without human oversight:** Do not rely on TwinX to execute irreversible financial, legal, medical, HR, or production-infrastructure actions without explicit human review.
- **Deceptive impersonation:** TwinX acts as an AI assistant representing its owner's context, not as a covert substitute for a human. Users should configure bot names, icons, and policies so participants clearly recognize they are interacting with an AI assistant.
- **Untrusted multi-user execution without OS isolation:** Local tools run with the signed-in workstation user's OS account privileges. Do not expose unrestricted tool access to untrusted callers, especially on hosts where OS-level sandboxing is unavailable or disabled.

## How does TwinX handle AI safety, limitations, and risk mitigation?

TwinX relies on the underlying LLM configured through GitHub Copilot CLI (or a user-configured BYOK provider) and inherits its limitations, along with risks associated with tool use and automated actions:

- **Inaccuracies and harmful content:** AI-generated responses, summaries, and code may be inaccurate, biased, harmful, or otherwise inappropriate. Verify outputs before relying on them or taking action.
- **Prompt injection and untrusted content:** Messages, documents, web pages, and third-party tools may contain misleading or malicious instructions. Before approving an action, verify its purpose, scope, and recipient, where applicable.
- **Unintended actions and information disclosure:** Depending on its permissions, TwinX may unintentionally modify files, execute actions, or disclose private information. Limit permissions and ensure recipients are authorized to access the information.
- **Built-in safeguards:**
  - Non-owner access defaults to `allowlist`.
  - `ExternalToolPolicy` defaults to `enabled: true`, `mode: "none"` for non-owners.
  - Copilot SDK OS-level sandboxing defaults to `enabled: true`, `sandboxMcpServers: true`, `allowBypass: false`, and denies outbound/host-local tool network access by default (see [SECURITY.md](SECURITY.md#local-execution-scope) and [Security & privacy](twin-relay/handbook/security-and-privacy.md#command-and-mcp-sandboxing-copilot-sandbox--mxc) for host-support checks, `failIfUnavailable`, and opt-in network exceptions).
  - WorkIQ MCP defaults to **OFF** across all conversations.
  - Ambient configuration discovery (`enableConfigDiscovery`) defaults to **OFF** (`false`), preventing silent loading of user-global `~/.copilot/` MCP servers/plugins or workspace `.mcp.json` / `.github/` configs unless the owner explicitly opts in via Console (**System Prompt > Default Twin > Main session settings > Scope & discovery > Config discovery**). Built-in TwinX tools, explicit skill/instruction directories, and explicitly opted-in built-in MCPs (such as WorkIQ) continue to work without ambient discovery.
  - GitHub Copilot Connectors (`MANAGED_MCP_SERVERS`) default to **OFF** across all conversations including Owner 1:1 (strict per-conversation opt-in, requiring `enableConfigDiscovery` in the default Copilot profile), and TwinX keeps the Copilot SDK's default `'in-memory'` MCP OAuth token storage rather than auto-enabling persistent storage.
  - Outbound AI reply review (`message-checks`) defaults to `mode: "on"` with `retryRejectedOutput: true` to independently check eligible replies before posting (verified Owner 1:1 chats are exempt; owners can disable or customize it in Console).
- **Safeguard limitations:** Copilot SDK `SandboxConfig` is experimental. Built-in file edits apply policy on a best-effort basis, and remote HTTP/SSE MCP servers operate outside the local OS sandbox. Application-level allowlists do not replace OS or network isolation. Protection may vary depending on configuration, permissions, and the underlying model provider.

## How are privacy and telemetry handled?

- **Bot activity:** Your organization operates the TwinX Relay in its Azure subscription. The Relay counts messages sent and received by each bot, excluding message content and credentials. Authorized administrators can access these statistics to monitor usage and troubleshoot delivery issues. Microsoft’s TwinX development team does not collect or manage these statistics.
- **Adopter-managed data:** Conversation databases (`twin.db`), logs, and local configuration are stored on the user's workstation. Relay metadata and conversation references are stored in the organization's Azure Table Storage using OAuth-only Entra RBAC (`allowSharedKeyAccess=false`).
- **Optional activity audit:** With separate owner approval, Copilot processes a bounded sample of shared chat and channel replies, nearby messages, names and conversation IDs across conversations. This experimental feature is off by default. The latest 30 reports stay on the workstation; scheduled summaries go to the verified owner's private Teams chat. See [reply review](twin-relay/handbook/reply-review.md) for scope and limits.
- **Model provider boundary:** Prompts and tool outputs are sent to the configured LLM backend (GitHub Copilot or a BYOK provider), subject to that provider's terms and data-handling policies.
- **Optional diagnostics:** Organizations may configure their own Azure Application Insights instance for their self-hosted TwinX Relay.

For more information about your organization's data processing practices, refer to your organization's applicable Privacy Notice.

## How should organizations evaluate and govern TwinX?

Before rolling TwinX out across a team, adopting organizations should:

1. Review [SECURITY.md](SECURITY.md), confirm host support for Copilot sandboxing (`MXC` / `Seatbelt` / `bwrap`), and decide whether to require a successful host check (`failIfUnavailable: true`).
2. Validate end-to-end access controls (owner vs. non-owner allowlist, `ExternalToolPolicy`, working hours, and outbound reply review) in an isolated test tenant or test chat (`http://127.0.0.1:7321`).
3. Audit any optional MCP servers or custom skills enabled for users, since third-party tools expand the data and action surface.
4. Establish organizational guidelines for human review of AI-drafted communications and code changes.

## Where do I report security or AI safety issues?

- **Exploitable security vulnerabilities or authorization bypasses:** Report privately through the Microsoft Security Response Center (MSRC) as described in [SECURITY.md](SECURITY.md).
- **Non-security AI behavior or documentation feedback:** Open a sanitized issue in [GitHub Issues](https://github.com/microsoft/TwinX/issues/new/choose).
