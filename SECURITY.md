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

The TwinX local client (`twin-main`) executes AI-assisted tools inside the bot owner's local workstation environment under the owner's local session permissions. Application-level tool allowlists help restrict which tools the model may invoke, but they are **not** an operating-system or network sandbox. Review the repository documentation for safety boundaries, limitations, and deployment best practices.
