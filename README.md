# TwinX

**TwinX** is an open-source, single-tenant, self-hosted AI assistant for Microsoft Teams backed by the GitHub Copilot SDK/CLI. Each adopting organization deploys its own Azure Relay and Portal inside its own Microsoft Entra ID tenant and Azure subscription, while every user runs their personal `twin-main` agent locally on their own workstation.

## Architecture

```text
Microsoft Teams
  <-> Your Azure Bot Service & twin-relay (Entra ID OIDC, routing, Teams delivery)
        <-> Twin Protocol (WSS /twin, native MSAL session auth)
              <-> Local twin-main (conversations, access control, MXC sandbox, SQLite)
                    <-> GitHub Copilot SDK / CLI
```

- **Single-tenant & self-hosted:** Microsoft does not host or operate a shared TwinX service or cloud storage. Adopters own their Entra tenant, Azure subscription, Bot resources, and local workstations.
- **Secretless by default:** Azure provisioning uses Managed Identities, Workload Identity Federation, and OAuth-only Azure Storage (`allowSharedKeyAccess=false`, `defaultToOAuthAuthentication=true`) — zero long-lived client secrets and zero storage account keys.
- **Secure defaults:** Fresh installs enable Copilot OS Command Sandboxing (MXC) on supported hosts, default non-owner access to `allowlist`, enable `ExternalToolPolicy` to block high-risk local tools for non-owners, and keep the local Console strictly on loopback (`http://127.0.0.1:7321`).

## Repository Structure

| Path | Description |
|---|---|
| `twin-main/` | Local per-user agent runtime, Copilot SDK worker, access controls, Console UI, and SQLite persistence |
| `twin-relay/` | Single-tenant Bot Framework bridge, `/twin` WebSocket relay, and self-service Portal (`/portal`) |
| `protocol/` | Shared TypeScript `.d.ts` contract definitions (`protocol/README.md`) |
| `twin-peer-service/` | Optional self-hosted Peer discovery and A2A collaboration service |
| `twin-identity-provider/` | Optional self-hosted UAMI token broker for scaling beyond single-App-Service identity limits |
| `scripts/` | Cross-platform deployment helpers and public lockfile verifier |

## Quickstart

- **Organization Admin (Azure Relay & Portal):** Follow [Self-Hosted Single-Tenant Deployment Guide](docs/external-tenant-deployment.md) using the cross-platform Node scripts `twin-relay/scripts/provision-external.mjs` and `twin-relay/scripts/deploy-external.mjs`.
- **End User (Local Agent):** Sign in to your organization's Portal to download `twin-bundle.zip` and your Teams app `.zip`, then build and run `twin-main` locally:

```bash
cd twin-main
npm ci
npm run build
node dist/index.js start
```

Open `http://127.0.0.1:7321`, import `twin-bundle.zip`, sign in via native MSAL (no Azure CLI or Azure subscription needed), and upload your Teams app `.zip` in Microsoft Teams.

For optional services (Peer Service, Identity Provider, WorkIQ MCP, full Fluent Emoji icon pack), see [Core vs. Optional Components](docs/optional-integrations.md).

## Security & Telemetry

- **Security reporting:** See [SECURITY.md](SECURITY.md). Report exploitable vulnerabilities and authorization bypasses privately via MSRC, not public GitHub issues.
- **Local execution boundary:** Local tools execute with the signed-in user's workstation privileges. TwinX enables Copilot MXC OS sandboxing by default on supported hosts; application-level allowlists are defense-in-depth and do not replace OS/network isolation.
- **Telemetry notice:** TwinX sends **no telemetry, analytics, or user content to Microsoft**. Adopting organizations may optionally attach their own Azure Application Insights instance to their self-hosted `twin-relay`.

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
