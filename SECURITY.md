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

### Local Execution Scope

The TwinX local client (`twin-main`) executes AI-assisted tools inside the bot owner's local workstation environment and enables GitHub Copilot SDK native OS-level command and local stdio MCP sandboxing **by default** on supported hosts (`twin-main/src/agent/sandbox.ts`: `enabled: true`, `sandboxMcpServers: true`, `addCurrentWorkingDirectory: true`, `allowTempStorage: true`, `allowBypass: false`):

- **OS-level confinement on supported hosts:** Copilot sandboxing uses **Microsoft Execution Containers (MXC)** on Windows (`BaseContainer` / `ProcessContainer`), **Seatbelt** on macOS, and **Bubblewrap (`bwrap`)** on Linux to confine shell commands and locally spawned stdio MCP servers. It supports configurable network egress policies (`userPolicy.network`, including outbound/local-network controls, host allow/block lists, and proxy routing) and an opt-in credential-masking proxy (`credentials.envVars`, substituting sentinels only over HTTPS to configured `injectHosts`).
- **Experimental status and boundaries:** Copilot SDK `SandboxConfig` is currently `@experimental`. Built-in file edits apply policy on a best-effort basis, and remote HTTP/SSE MCP servers hosted outside the local machine are not confined by the local OS sandbox. Before creating or resuming a session, `twin-main` probes `client.rpc.sandbox.getHostSupport()` and surfaces explicit diagnostics when a host lacks full or partial sandbox prerequisites. When MXC sandboxing is unavailable (with default `failIfUnavailable: false`) or explicitly disabled (`{ enabled: false }`), tools execute under the bot owner's local session permissions — application-level tool allowlists alone are **not** an operating-system or network sandbox.
- **Hardening and enterprise managed policy:** Ad-hoc sandbox bypass requests remain disabled by default (`allowBypass: false`), and enterprise managed policy floors enforced by the Copilot runtime always take precedence. Organizations requiring strict fail-closed enforcement on hosts without OS sandbox support should set `failIfUnavailable: true` in `local-overrides.json` (`sandbox`) so sessions fail with `SANDBOX_UNAVAILABLE` rather than falling back to unsandboxed execution. Review the repository documentation for safety boundaries, limitations, and deployment best practices.
