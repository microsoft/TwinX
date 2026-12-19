# TwinX

[![CI](https://github.com/microsoft/TwinX/actions/workflows/ci.yml/badge.svg)](https://github.com/microsoft/TwinX/actions/workflows/ci.yml)
[![CodeQL](https://github.com/microsoft/TwinX/actions/workflows/codeql.yml/badge.svg)](https://github.com/microsoft/TwinX/actions/workflows/codeql.yml)
[![Security Scan (MSDO)](https://github.com/microsoft/TwinX/actions/workflows/security-scan.yml/badge.svg)](https://github.com/microsoft/TwinX/actions/workflows/security-scan.yml)
[![License: MIT](https://img.shields.io/badge/License-MIT-blue.svg)](LICENSE)
[![Node.js 24+](https://img.shields.io/badge/Node.js-24%2B-339933.svg)](.node-version)

**TwinX** is an open-source, single-tenant, self-hosted AI assistant for Microsoft Teams backed by the GitHub Copilot SDK/CLI. Each adopting organization deploys its own Azure Relay and Portal inside its own Microsoft Entra ID tenant and Azure subscription, while every user runs their personal `twin-main` agent locally on their own workstation.

## Architecture

```mermaid
flowchart LR
    T[Microsoft Teams<br/>Your Tenant] <-->|Bot Framework| R[twin-relay & Portal<br/>Your Azure Subscription<br/>Entra ID OIDC + OAuth Tables]
    R <-->|WSS /twin<br/>Native MSAL Auth| M[Local twin-main<br/>Access Control, MXC Sandbox,<br/>Loopback Console, SQLite]
    M <--> C[GitHub Copilot SDK / CLI]
```

- **Single-tenant & self-hosted:** Microsoft does not host or operate a shared TwinX service or cloud storage. Adopters own their Entra tenant, Azure subscription, Bot resources, and local workstations.
- **Secretless by default:** Azure provisioning uses Managed Identities, Workload Identity Federation, and OAuth-only Azure Storage (`allowSharedKeyAccess=false`, `defaultToOAuthAuthentication=true`) — zero long-lived client secrets and zero storage account keys.
- **Secure defaults:** Fresh installs enable Copilot OS Command Sandboxing (MXC / Seatbelt / `bwrap`) on supported hosts, default non-owner access to `allowlist`, enable `ExternalToolPolicy` to block high-risk local tools for non-owners, keep WorkIQ MCP off by default, and keep the local Console strictly on loopback (`http://127.0.0.1:7321`).

## Product Preview

<table>
  <tr>
    <td><strong>Microsoft Teams Collaboration</strong></td>
    <td><strong>Self-Hosted TwinX Portal</strong></td>
  </tr>
  <tr>
    <td><img src="docs/images/teams-chat-preview.png" alt="TwinX participating in a Microsoft Teams group chat clearly identified as a bot" width="520" /></td>
    <td><img src="docs/images/portal-bot-register.png" alt="TwinX self-hosted Portal bot registration form with Managed Identity provisioning and icon picker" width="520" /></td>
  </tr>
</table>

**Local Console (`http://127.0.0.1:7321`)** — loopback-only management UI for conversations, access controls, schedules, and Copilot settings:

![TwinX Local Console Conversations view showing active Teams chats and channels connected to the self-hosted Relay](docs/images/local-console.png)

## Repository Structure

| Path | Description |
|---|---|
| [`twin-main/`](twin-main/README.md) | Local per-user agent runtime, Copilot SDK worker, access controls, Console UI, and SQLite persistence |
| [`twin-relay/`](twin-relay/README.md) | Single-tenant Bot Framework bridge, `/twin` WebSocket relay, self-service Portal (`/portal`), and bundled user [Handbook](docs/README.md#user-handbook-twin-relayhandbook) |
| [`protocol/`](protocol/README.md) | Shared TypeScript `.d.ts` contract definitions between `twin-main` and `twin-relay` |
| [`twin-peer-service/`](twin-peer-service/README.md) | Optional self-hosted Peer discovery and A2A collaboration service |
| [`twin-identity-provider/`](twin-identity-provider/README.md) | Optional self-hosted UAMI token broker for scaling beyond single-App-Service identity limits |
| [`docs/`](docs/README.md) | Deployment, local development, optional integrations, troubleshooting, and Handbook index |
| `scripts/` | Cross-platform deployment helpers and public lockfile verifier |

## Quickstart

- **Organization Admin (Azure Relay & Portal):** Follow the [Self-Hosted Single-Tenant Deployment Guide](docs/external-tenant-deployment.md) (includes prerequisites, cost estimate, and resource clean-up) using `twin-relay/scripts/provision-external.mjs` and `twin-relay/scripts/deploy-external.mjs`.
- **End User (Local Agent):** Prerequisites are **Node.js 24+** (matching `.node-version`) and **GitHub Copilot CLI** (`@github/copilot`); no Azure CLI or Azure subscription is required. Sign in to your organization's Portal to download your bot `.zip` (one combined package used for both local Console onboarding and Teams app upload), then build and run `twin-main` locally from source:

```bash
npm run setup
cd twin-main
node dist/index.js start
```

To upgrade an existing client later, choose either command:
- **From Git source:** `git pull --ff-only && npm run setup` then `node dist/index.js restart --all --if-idle` (from `twin-main/`).
- **Offline from an organization-shared `.zip`** (built once via `npm run pack:client`): `node dist/index.js upgrade --from <path-to-zip> [--sha256 <hash>]`.

Open `http://127.0.0.1:7321`, import the downloaded `.zip`, complete native Microsoft Entra MSAL sign-in in Console (or run `node dist/index.js auth login`), verify GitHub Copilot CLI sign-in (`node dist/index.js login --check` or `node dist/index.js login`), and upload the same `.zip` in Microsoft Teams. See [`twin-main/README.md`](twin-main/README.md) for all `node dist/index.js <command>` subcommands (including `stop --if-idle`, `restart --if-idle`, and `upgrade --from <zip>`).

## Documentation

| Guide | Audience |
|---|---|
| [Documentation Index & User Handbook](docs/README.md) | Everyone — full index including all 27 end-user Handbook chapters |
| [Self-Hosted Single-Tenant Deployment Guide](docs/external-tenant-deployment.md) | Organization admins — provisioning, deployment, cost estimate, clean-up |
| [Core vs. Optional Components](docs/optional-integrations.md) | Admins & architects — Peer Service, Identity Provider, WorkIQ MCP, icons |
| [Local Development Guide](docs/local-development.md) | Contributors — cloud-free builds, unit tests, Node.js version matrix |
| [Troubleshooting Guide](docs/troubleshooting.md) | Admins & end users — Entra/RBAC, Teams sideload, MSAL, MXC sandbox |
| [Relay Operations Runbook](twin-relay/RUNBOOK.md) | Organization admins — Quick Index, provisioning, deployment, registry ops, and troubleshooting |
| [Responsible AI Transparency FAQs](TRANSPARENCY_FAQ.md) | Reviewers & adopters — intended uses, limitations, safety defaults |

## Security, Responsible AI & Support

- **Security reporting:** See [SECURITY.md](SECURITY.md). Report exploitable vulnerabilities and authorization bypasses privately via MSRC, not public GitHub issues.
- **Local execution boundary:** Local tools execute with the signed-in user's workstation privileges. TwinX enables Copilot MXC OS sandboxing by default on supported hosts; application-level allowlists are defense-in-depth and do not replace OS/network isolation.
- **Responsible AI:** See [TRANSPARENCY_FAQ.md](TRANSPARENCY_FAQ.md) for intended uses, limitations, and human-oversight guidance.
- **Telemetry notice:** TwinX sends **no telemetry, analytics, or user content to Microsoft**. Adopting organizations may optionally attach their own Azure Application Insights instance to their self-hosted `twin-relay`.
- **Support:** See [SUPPORT.md](SUPPORT.md) for issue reporting and community support expectations.

## Contributing

See [CONTRIBUTING.md](CONTRIBUTING.md) for local build/test commands and pull request guidelines.

This project welcomes contributions and suggestions.  Most contributions require you to agree to a
Contributor License Agreement (CLA) declaring that you have the right to, and actually do, grant us
the rights to use your contribution. For details, visit [Contributor License Agreements](https://cla.opensource.microsoft.com).

When you submit a pull request, a CLA bot will automatically determine whether you need to provide
a CLA and decorate the PR appropriately (e.g., status check, comment). Simply follow the instructions
provided by the bot. You will only need to do this once across all repos using our CLA.

This project has adopted the [Microsoft Open Source Code of Conduct](https://opensource.microsoft.com/codeofconduct/).
For more information see the [Code of Conduct FAQ](https://opensource.microsoft.com/codeofconduct/faq/) or
contact [opencode@microsoft.com](mailto:opencode@microsoft.com) with any additional questions or comments.

## Trademarks

This project may contain trademarks or logos for projects, products, or services. Authorized use of Microsoft
trademarks or logos is subject to and must follow
[Microsoft's Trademark & Brand Guidelines](https://www.microsoft.com/legal/intellectualproperty/trademarks/usage/general).
Use of Microsoft trademarks or logos in modified versions of this project must not cause confusion or imply Microsoft sponsorship.
Any use of third-party trademarks or logos are subject to those third-party's policies.
