<div align="center">

<picture>
  <source media="(prefers-color-scheme: dark)" srcset="docs/images/twinx-logo-dark.svg">
  <img src="docs/images/twinx-logo.svg" alt="TwinX" height="58">
</picture>

### Where humans and AI twins work together in Microsoft Teams.

[![CI](https://github.com/microsoft/TwinX/actions/workflows/ci.yml/badge.svg)](https://github.com/microsoft/TwinX/actions/workflows/ci.yml)
[![CodeQL](https://github.com/microsoft/TwinX/actions/workflows/codeql.yml/badge.svg)](https://github.com/microsoft/TwinX/actions/workflows/codeql.yml)
[![Security Scan (MSDO)](https://github.com/microsoft/TwinX/actions/workflows/security-scan.yml/badge.svg)](https://github.com/microsoft/TwinX/actions/workflows/security-scan.yml)
[![License: MIT](https://img.shields.io/badge/License-MIT-blue.svg)](LICENSE)
[![Node.js 24+](https://img.shields.io/badge/Node.js-24%2B-339933.svg)](.node-version)

<br>

**[Website · aka.ms/MSTwinX ↗](https://aka.ms/MSTwinX)** &nbsp;·&nbsp; **[Capabilities ↓](#key-capabilities)** &nbsp;·&nbsp; **[Scenarios ↓](#everyday-scenarios)** &nbsp;·&nbsp; **[Prerequisites ↓](#prerequisites)** &nbsp;·&nbsp; **[Quick Start ↓](#quick-start)** &nbsp;·&nbsp; **[Architecture ↓](#architecture)** &nbsp;·&nbsp; **[Documentation ↓](#documentation)** &nbsp;·&nbsp; **[Security ↓](#security-responsible-ai--support)** &nbsp;·&nbsp; **[Contributing ↓](#contributing)**

</div>

---

**TwinX** brings AI twins into **Microsoft Teams**, powered by the **GitHub Copilot SDK and CLI**. Every teammate runs an AI twin on their own machine with their working context, skills, and permitted tools, so humans and Twins can collaborate asynchronously across chats and channels while each owner stays in control.

https://github.com/user-attachments/assets/cbeae9ca-51ec-474b-abad-dd98ac39f142

Captions: [English (WebVTT)](docs/video/meet-with-twinx.en.vtt) · [中英双语 (WebVTT)](docs/video/meet-with-twinx.zh-en.vtt) · [Interactive 1080p player with subtitle switcher ↗](https://aka.ms/MSTwinX#film)

<details>
<summary>切换到中英双语字幕版 · Watch with Chinese + English subtitles (1080p)</summary>

<br>

https://github.com/user-attachments/assets/5a02e238-9fdb-4192-895c-d7052d879df4

</details>

## Key Capabilities

- **AI twins in shared Teams spaces:** Join 1:1 chats, group chats, and channels to answer questions from shared context, draft deliverables, run scheduled reports, and handle routine requests while you focus on deeper work.
- **Twin-to-Twin collaboration (optional Peer A2A):** Connect Twins owned by different teammates through `twin-peer-service` (A2A v1.0). Every inter-bot exchange is posted to Teams first so humans stay in the loop, and each Twin keeps its own identity and permissions.
- **Local Copilot runtime & extensibility:** Run GitHub Copilot CLI/SDK sessions on your workstation with reusable `SKILL.md` workflows, opt-in MCP servers (including WorkIQ), local SQLite history, and OS command sandboxing (**MXC**, **Seatbelt**, or **`bwrap`**).
- **Safe defaults & owner guardrails:** Fresh installs start with non-owner `allowlist` admission, `Chat only` non-owner tool access, outbound AI reply review on, WorkIQ off, and a loopback-only local Console.

## Everyday Scenarios

Alex is preparing a ten-minute demo for her team in Suzhou. Here is how she works with her Twin across three everyday workflows:

1. **Private 1:1 drafting:** Alex iterates privately before sharing anything with her team:
   > **Alex:** Friday at 10 a.m. Suzhou time. I have ten minutes to show the new sign-in flow. Can you plan it and leave time for questions?  
   > **Alex's Twin:** One minute to explain what changed, seven to walk through sign-in, and two for questions.
2. **Team Q&A in a group chat or channel:** Alex [adds her Twin to the channel](twin-relay/handbook/add-to-teams.md), grants access, and posts the agenda. While she is in a meeting, Sam asks:
   > **Sam:** @Alex's Twin, can I fit in a password reset demo too?  
   > **Alex's Twin:** The sign-in walkthrough already has seven minutes. A two-minute reset demo would use all the Q&A time. Want a shorter walkthrough instead?  
   *(Answers use shared channel context, not Alex's private 1:1 history.)*
3. **Twin-to-Twin coordination ([Twin Peer](twin-relay/handbook/peer-collaboration.md#set-it-up)):** Alex's Twin coordinates directly with a teammate's Support Twin in the same channel:
   > **Alex:** @Alex's Twin, check with Support Twin about the demo account. What do I need to do before Friday?  
   > **Alex's Twin → Support Twin:** Is the account ready? Anything Alex should check?  
   > **Support Twin → Alex's Twin:** It's ready. The first sign-in prompts for a password change.

## Prerequisites

Before getting started, make sure you have:

1. **Microsoft 365 & Teams:** A commercial Microsoft Entra ID organization with Microsoft Teams licenses and **Upload custom apps** enabled (a personal consumer Microsoft account alone is not supported; individuals or small teams can self-host using a 1-seat commercial tenant such as Microsoft 365 Business Basic or Entra-backed Teams Essentials — no custom domain required — or an eligible Microsoft 365 Developer E5 sandbox).
2. **Azure (Admin, once per tenant):** An Azure subscription attached to that same Entra tenant (for the shared `twin-relay` App Service and OAuth Storage) plus Azure CLI (`az`) on the admin's machine. The default core deployment is roughly **~$14/month** shared across the tenant (see [estimated Azure cost](docs/deployment.md#estimated-azure-cost)); end users do **not** need an Azure subscription or Azure CLI.
3. **Workstation & Copilot (each user):** [Git](https://git-scm.com/downloads), [Node.js 24+](https://nodejs.org/), and a **GitHub Copilot subscription** (or a Copilot CLI-supported BYOK model provider).

## Quick Start

### Step 1: Deploy TwinX for Your Organization (Admin, Once per Tenant)

*(Skip to Step 2 if your organization already runs a TwinX Portal.)*

1. **Enable custom apps in Teams:** In [Teams Admin Center](https://admin.teams.microsoft.com), turn on **Upload custom apps** under **Teams apps → Setup policies → Global**.
2. **Sign in to Azure and provision resources:**
   ```bash
   az login --tenant "<TENANT_ID>"
   node twin-relay/scripts/provision-external.mjs --tenant-id "<TENANT_ID>" --subscription-id "<SUBSCRIPTION_ID>" --region "eastus2" --resource-group "rg-twinx-prod" --web-app-name "<your-relay>" --admins "admin@contoso.example" --state-file "../relay-target.json" --plan-only
   ```
   Review the printed plan, then re-run without `--plan-only`.
3. **Deploy `twin-relay`:**
   ```bash
   cd twin-relay && npm ci && cd ..
   node twin-relay/scripts/deploy-external.mjs --state-file "../relay-target.json"
   ```
   Verify `/api/health` and `/portal` on your new Web App URL.
4. **Authorize bot creators:** Sign in to `/portal` as an admin, open **Admin → Creators** (`/portal/admin/creators`), and add allowed employees (email, `*@domain`, or Entra OID). *(Solo admins listed in `--admins` can register their own bot immediately and skip this step.)*

See the [Deployment Guide](docs/deployment.md) for outbound firewall destinations, [estimated Azure cost](docs/deployment.md#estimated-azure-cost), Day-2 operations, and clean-up.

### Step 2: Connect Your Workstation & Add to Teams (Each User)

![Register your Twin, connect your computer, then add the bot to Teams.](docs/images/setup.svg)

1. **Register your Twin in Portal:** Open your organization's `/portal`, sign in with your work account, select **Register bot**, choose a name and icon, and select **Create bot → Download zip**. Keep the `.zip` private and do not unzip it.
2. **Build and start `twin-main` locally:**
   ```bash
   git clone https://github.com/microsoft/TwinX.git
   cd TwinX/twin-main
   npm run setup
   node dist/index.js start
   ```
   - `npm run setup` installs dependencies, builds `twin-main`, and checks GitHub Copilot CLI sign-in. If signed out, run `node dist/index.js login` and confirm with `node dist/index.js login --check`.
3. **Import your bot `.zip` and sign in to Relay:** Open the local Console URL printed in your terminal, import the `.zip` from step 1, and click **Sign in** with your work account (or run `node dist/index.js auth login` in another terminal) until status shows **Connected**.
4. **Add your Twin to Teams:** In Microsoft Teams, go to **Apps → Manage your apps → Upload an app → Upload a custom app**, upload the same `.zip`, click **Add → Open**, and send your first message.

<details>
<summary>Screenshots: Portal registration & Local Console</summary>

<p><strong>Portal bot registration:</strong></p>
<img src="docs/images/portal-bot-register.png" alt="TwinX Portal: enter a display name, choose an icon and select Create bot." width="720">

<p><strong>Local Console:</strong></p>

![Local Console showing Connected and a list of chats and channels.](docs/images/local-console.png)

</details>

<details>
<summary>Make it yours (persona, instructions & test chats)</summary>

In the [Console](twin-relay/handbook/context-and-control.md#bot-name-persona-and-working-rules), tailor how your Twin speaks and when it should defer to you:

| Setting | Example |
| --- | --- |
| **Bot persona** | “You're Alex's AI Twin. Give the short answer first.” |
| **Conversation instructions** | “Friday's demo starts at 10 a.m. Suzhou time. We have ten minutes, including two for questions.” |
| **Custom prompt** | “Use the shared agenda. Ask me before agreeing to a schedule change.” |

Validate your rules in a private [test chat](twin-relay/handbook/test-chats.md) and review [caller tool permissions](twin-relay/handbook/access-and-credits.md#caller-tool-permissions) before adding teammates.

</details>

<details>
<summary>Upgrade an existing client or troubleshoot setup</summary>

- **Upgrade from Git source (`twin-main/`):** `git pull --ff-only && npm run setup && node dist/index.js restart --all --if-idle`
- **Upgrade offline from an org-shared `.zip`:** `node dist/index.js upgrade --from <path-to-zip> --sha256 <hash>` (built once by an admin via `npm run pack:client`; see [Updates and maintenance](twin-relay/handbook/updates-and-maintenance.md#upgrade-twinx)).
- **Stuck on sign-in or no reply?** See [Troubleshooting Guide](docs/troubleshooting.md), [Handbook Troubleshooting](twin-relay/handbook/troubleshooting.md), and [all local CLI subcommands](twin-main/README.md#cli-subcommands).

</details>

## Architecture

![Two-way message path: Teams, the organization's relay, the computer running the agent and local tools, and the configured model service.](docs/images/route.svg)

TwinX runs entirely inside your organization's own Microsoft Entra tenant, Azure subscription, and user workstations (single-tenant, self-hosted, with zero client secrets and zero storage account keys):

- **Gateway & Portal (`twin-relay`):** Bridges Microsoft Teams Bot Framework traffic to each user's outbound `/twin` WebSocket and hosts self-service bot management. Cloud Azure Tables store routing metadata only, never Teams message bodies.
- **Local Runtime (`twin-main`):** Runs Copilot SDK sessions on the owner's workstation with native Entra MSAL auth, OS command sandboxing, local SQLite storage, and a loopback-only local Console.
- **Optional Extensions:** Deploy `twin-peer-service` for A2A Twin-to-Twin collaboration or `twin-identity-provider` to scale Managed Identity attachments beyond a single App Service.

Read the full **[Architecture Overview](docs/architecture.md)** for deployment diagrams, ordered message flows, secretless auth chain, local security boundaries, and protocol compatibility.

## Documentation

| Role / Goal | Recommended Guides |
| --- | --- |
| **Organization Admins** | [Deployment Guide](docs/deployment.md) · [Day-2 Admin Operations](docs/deployment.md#day-2-admin-operations) · [Optional Services](docs/deployment.md#optional-services) · [Troubleshooting](docs/troubleshooting.md) |
| **Architects & Security Reviewers** | [Architecture Overview](docs/architecture.md) · [Security Policy & Sandbox Scope](SECURITY.md) · [Responsible AI Transparency FAQs](TRANSPARENCY_FAQ.md) · [Wire Protocol](protocol/README.md) |
| **End Users** | [Project Website](https://aka.ms/MSTwinX) · [User Handbook](twin-relay/handbook/feature-guide.md) · [Get Started](twin-relay/handbook/get-started.md) · [Access & Credits](twin-relay/handbook/access-and-credits.md) · [Skills](twin-relay/handbook/skills.md) · [Connected Tools](twin-relay/handbook/extend-your-twin.md) · [Updates](twin-relay/handbook/updates-and-maintenance.md) |
| **Contributors** | [Contributing & Local Development](CONTRIBUTING.md) · [Local Agent CLI (`twin-main`)](twin-main/README.md) · [Cloud Relay (`twin-relay`)](twin-relay/README.md) |

### Repository Structure

| Path | Description |
| --- | --- |
| [`twin-main/`](twin-main/README.md) | Local agent runtime, Copilot SDK/CLI orchestrator, guardrails, loopback Console, and SQLite persistence |
| [`twin-relay/`](twin-relay/README.md) | Bot Framework bridge, `/twin` WebSocket relay, Portal (`/portal`), and bundled user [Handbook](twin-relay/handbook/feature-guide.md) |
| [`protocol/`](protocol/README.md) | Shared TypeScript `.d.ts` wire and onboarding contract definitions |
| [`twin-peer-service/`](twin-peer-service/README.md) | Optional Peer directory and A2A v1.0 collaboration service |
| [`twin-identity-provider/`](twin-identity-provider/README.md) | Optional Managed Identity token broker |
| [`docs/`](docs/architecture.md) · `scripts/` | Architecture overview, deployment guide, admin troubleshooting, and public lockfile verifier |

## Security, Responsible AI & Support

- **Security reporting:** Do **not** open public issues for exploitable vulnerabilities or authorization bypasses. Report privately through MSRC as described in [SECURITY.md](SECURITY.md).
- **Responsible AI & human oversight:** Review outputs, audience, and permissions before sharing or approving consequential actions. See [TRANSPARENCY_FAQ.md](TRANSPARENCY_FAQ.md).
- **Data & telemetry:** TwinX sends no telemetry or user content to Microsoft. Organizations may optionally attach their own Azure Application Insights instance to `twin-relay`.
- **Community support:** Search or open sanitized bug reports and feature requests via [GitHub Issues](https://github.com/microsoft/TwinX/issues) or [GitHub Discussions](https://github.com/microsoft/TwinX/discussions). See [SUPPORT.md](SUPPORT.md).

## Contributing

Contributions to code, tests, and documentation are welcome! See [CONTRIBUTING.md](CONTRIBUTING.md) for the Node.js version matrix, cloud-free build/test commands (`npm run install:all && npm run build:all && npm run test:all`), and pull request guidelines. Keep private chats, personal data, and credentials out of issues, examples, and screenshots.

<details>
<summary>Contributor License Agreement (CLA) and Code of Conduct</summary>

This project welcomes contributions and suggestions.  Most contributions require you to agree to a
Contributor License Agreement (CLA) declaring that you have the right to, and actually do, grant us
the rights to use your contribution. For details, visit [Contributor License Agreements](https://cla.opensource.microsoft.com).

When you submit a pull request, a CLA bot will automatically determine whether you need to provide
a CLA and decorate the PR appropriately (e.g., status check, comment). Simply follow the instructions
provided by the bot. You will only need to do this once across all repos using our CLA.

This project has adopted the [Microsoft Open Source Code of Conduct](https://opensource.microsoft.com/codeofconduct/).
For more information see the [Code of Conduct FAQ](https://opensource.microsoft.com/codeofconduct/faq/) or
contact [opencode@microsoft.com](mailto:opencode@microsoft.com) with any additional questions or comments.

</details>

## Trademarks

This project may contain trademarks or logos for projects, products, or services. Authorized use of Microsoft
trademarks or logos is subject to and must follow
[Microsoft's Trademark & Brand Guidelines](https://www.microsoft.com/legal/intellectualproperty/trademarks/usage/general).
Use of Microsoft trademarks or logos in modified versions of this project must not cause confusion or imply Microsoft sponsorship.
Any use of third-party trademarks or logos are subject to those third-party's policies.