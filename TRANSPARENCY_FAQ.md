# Responsible AI Transparency FAQs

## What is TwinX?

TwinX is an open-source, single-tenant, self-hosted AI assistant bridge for Microsoft Teams backed by the GitHub Copilot SDK and CLI. Each adopting organization deploys its own Azure Relay and Portal (`twin-relay`) inside its own Microsoft Entra ID tenant and Azure subscription, while each user runs their personal agent runtime (`twin-main`) locally on their own workstation.

Microsoft does not host or operate a shared multi-tenant TwinX cloud service for external organizations.

## What can TwinX do?

TwinX enables an organization's users to interact with a personal Copilot-powered assistant from Microsoft Teams:

- **Teams 1:1, group chat, and channel conversations:** Route authorized Teams messages through the organization's self-hosted Relay to the owner's local `twin-main` agent.
- **Local tool and MCP execution:** Run GitHub Copilot CLI tools, skills, and opt-in MCP servers inside the owner's workstation environment, with OS-level command sandboxing (MXC / Seatbelt / Bubblewrap) enabled by default on supported hosts.
- **Access control and guardrails:** Restrict non-owner participation via per-conversation allowlists (`allowlist` by default), `ExternalToolPolicy` (default `mode: "none"` for non-owners), optional outbound AI reply review, working-hours gating, and non-owner risk detection.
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

Because TwinX delegates reasoning and generation to the underlying LLM configured through GitHub Copilot CLI (or a user-configured BYOK provider), it inherits standard LLM limitations:

- **Inaccuracies and hallucinations:** Generated responses, summaries, and code may contain factual errors or subtle defects. Verify outputs before acting on them.
- **Prompt injection and untrusted content:** Messages from non-owners, shared documents, web content, or third-party MCP servers can contain adversarial instructions. TwinX applies defense-in-depth defaults:
  - Non-owner access defaults to `allowlist`.
  - `ExternalToolPolicy` defaults to `enabled: true`, `mode: "none"` for non-owners.
  - Copilot SDK OS-level sandboxing defaults to `enabled: true`, `sandboxMcpServers: true`, `allowBypass: false`. If Copilot reports the host is unsupported, TwinX blocks session creation or resume with `SANDBOX_UNAVAILABLE` instead of sending the message to the model. If the check is missing or fails, TwinX keeps sandboxing enabled and relies on Copilot for enforcement unless `sandbox.failIfUnavailable: true` also blocks these sessions.
  - WorkIQ MCP defaults to **OFF** across all conversations.
  - Optional outbound reply review (`message-review`) can run an independent check before posting eligible replies.
- **Execution boundary awareness:** Copilot SDK `SandboxConfig` is currently `@experimental`, built-in file edits apply policy on a best-effort basis, and remote HTTP/SSE MCP servers run outside the local OS sandbox. Application-level allowlists are defense-in-depth and do not replace OS or network isolation.

## How are privacy and telemetry handled?

- **Zero Microsoft telemetry:** TwinX sends no telemetry, analytics, or user conversation content to Microsoft.
- **Adopter-owned data:** Conversation databases (`twin.db`), logs, and local configuration stay on the user's workstation; Relay metadata and conversation references stay in the adopting organization's own Azure Table Storage using OAuth-only Entra RBAC (`allowSharedKeyAccess=false`).
- **Model provider boundary:** Prompts and tool outputs are sent to whichever LLM backend the user configures in GitHub Copilot CLI (GitHub Copilot or a BYOK provider), subject to that provider's terms and data-handling policies.
- **Optional diagnostics:** Adopting organizations may optionally configure their own Azure Application Insights instance on their self-hosted `twin-relay`.

## How should organizations evaluate and govern TwinX?

Before rolling TwinX out across a team, adopting organizations should:

1. Review [SECURITY.md](SECURITY.md), confirm host support for Copilot sandboxing (`MXC` / `Seatbelt` / `bwrap`), and decide whether to require a successful host check (`failIfUnavailable: true`).
2. Validate end-to-end access controls (owner vs. non-owner allowlist, `ExternalToolPolicy`, working hours, and outbound reply review) in an isolated test tenant or test chat (`http://127.0.0.1:7321`).
3. Audit any optional MCP servers or custom skills enabled for users, since third-party tools expand the data and action surface.
4. Establish organizational guidelines for human review of AI-drafted communications and code changes.

## Where do I report security or AI safety issues?

- **Exploitable security vulnerabilities or authorization bypasses:** Report privately through the Microsoft Security Response Center (MSRC) as described in [SECURITY.md](SECURITY.md).
- **Non-security AI behavior or documentation feedback:** Open a sanitized issue in [GitHub Issues](https://github.com/microsoft/TwinX/issues/new/choose).
