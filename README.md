<div align="center">

# TwinX

### Personal AI twins for AI-native organizations — collaborating with humans and each other in Microsoft Teams

[![CI](https://github.com/microsoft/TwinX/actions/workflows/ci.yml/badge.svg)](https://github.com/microsoft/TwinX/actions/workflows/ci.yml)
[![CodeQL](https://github.com/microsoft/TwinX/actions/workflows/codeql.yml/badge.svg)](https://github.com/microsoft/TwinX/actions/workflows/codeql.yml)
[![Security Scan (MSDO)](https://github.com/microsoft/TwinX/actions/workflows/security-scan.yml/badge.svg)](https://github.com/microsoft/TwinX/actions/workflows/security-scan.yml)
[![License: MIT](https://img.shields.io/badge/License-MIT-blue.svg)](LICENSE)
[![Node.js 24+](https://img.shields.io/badge/Node.js-24%2B-339933.svg)](.node-version)

<br>

**[Key Capabilities ↓](#key-capabilities)** &nbsp;·&nbsp; **[Scenarios ↓](#everyday-scenarios)** &nbsp;·&nbsp; **[Quick Start ↓](#quick-start)** &nbsp;·&nbsp; **[Architecture ↓](#architecture)** &nbsp;·&nbsp; **[Documentation ↓](#documentation)** &nbsp;·&nbsp; **[Security ↓](#security-responsible-ai--support)** &nbsp;·&nbsp; **[Contributing ↓](#contributing)**

</div>

---

**TwinX** brings human-AI and Twin-to-Twin collaboration into **Microsoft Teams**, powered by the **GitHub Copilot SDK and CLI**. Every team member runs a personal AI twin locally on their workstation — carrying their working context, skills, and permitted tools — so teammates and other Twins can collaborate asynchronously across chats and channels while every owner keeps full control.

> Open-source, single-tenant, and self-hosted: everything runs in your own Microsoft Entra tenant, Azure subscription, and local workstation. No telemetry or message content is ever sent to Microsoft.

---

## Key Capabilities

- **Personal AI twins in shared Teams spaces:** Each person's Twin works alongside humans in 1:1 chats, group chats, and channels — answering routine questions from shared context, running scheduled work, and executing tasks without interrupting the owner.
- **Twin-to-Twin collaboration (optional Peer A2A):** Twins owned by different teammates coordinate directly via self-hosted `twin-peer-service` (A2A v1.0). Every inter-bot exchange is posted to Teams first so humans stay in the loop, and each Twin keeps its own identity and permissions.
- **Local Copilot runtime & OS sandboxing:** `twin-main` runs on the owner's workstation with GitHub Copilot CLI/SDK, reusable `SKILL.md` workflows, opt-in MCP servers (including SHA-512-verified WorkIQ), local SQLite state, and OS command sandboxing (**MXC** / **Seatbelt** / **`bwrap`**) with default-deny tool network access.
- **Owner-controlled guardrails by default:** Fresh installs default non-owner admission to `allowlist`, non-owner tools to `Chat only`, outbound AI reply review on, WorkIQ MCP off, and Console strictly on loopback (`http://127.0.0.1:7321`).
- **Single-tenant, self-hosted & secretless:** Organizations deploy `twin-relay` and Portal in their own Azure subscription and Entra tenant using Managed Identities, Workload Identity Federation, and OAuth-only Azure Tables (routing metadata only — **never Teams message bodies**). End users sign in via native Entra MSAL with **no Azure CLI required**.

---

## Everyday Scenarios

https://github.com/user-attachments/assets/702ec896-398c-417c-94df-17389036588f

[English captions (WebVTT)](docs/video/meet-with-twinx.en.vtt)

Alex is preparing a ten-minute demo for her team in Suzhou. Here is how she uses her Twin across three everyday workflows:

1. **Private 1:1 drafting** — Alex iterates privately before sharing anything with her team:
   > **Alex:** Friday at 10 a.m. Suzhou time. I have ten minutes to show the new sign-in flow. Can you plan it and leave time for questions?  
   > **Alex's Twin:** One minute to explain what changed, seven to walk through sign-in, and two for questions.
2. **Team Q&A in a group chat or channel** — Alex [adds her Twin to the channel](twin-relay/handbook/add-to-teams.md), grants access, and posts the agenda. While she is in a meeting, Sam asks:
   > **Sam:** @Alex's Twin, can I fit in a password reset demo too?  
   > **Alex's Twin:** The sign-in walkthrough already has seven minutes. A two-minute reset demo would use all the Q&A time. Want a shorter walkthrough instead?  
   *(Answers use shared channel context, not Alex's private 1:1 history.)*
3. **Optional Twin-to-Twin coordination ([Twin Peer](twin-relay/handbook/peer-collaboration.md#set-it-up))** — Alex's Twin coordinates directly with a teammate's Support Twin in the same channel (every inter-bot message is posted to Teams first so humans stay in the loop, and each Twin keeps its own permissions):
   > **Alex:** @Alex's Twin, check with Support Twin about the demo account. What do I need to do before Friday?  
   > **Alex's Twin → Support Twin:** Is the account ready? Anything Alex should check?  
   > **Support Twin → Alex's Twin:** It's ready. The first sign-in prompts for a password change.

---

<a id="quickstart"></a>

## Quick Start

TwinX has two setup roles: an **Organization Admin** deploys the shared Relay/Portal once per tenant, and each **End User** connects their own workstation.

### Option A — Organization Admin (Once per Tenant)

Requires a Global Commercial Cloud Microsoft Entra ID tenant with Teams, an attached Azure subscription, Node.js 24+, and Azure CLI (`az`).

1. **Enable custom apps in Teams:** In [Teams Admin Center](https://admin.teams.microsoft.com), turn on **Upload custom apps** under **Teams apps → Setup policies**.
2. **Provision secretless Azure & Entra resources:** Preview with `--plan-only`, then run `node twin-relay/scripts/provision-external.mjs ...`.
3. **Deploy `twin-relay`:** Run `node twin-relay/scripts/deploy-external.mjs ...` and verify `/api/health` and `/portal`.
4. **Authorize initial creators:** Add allowed employees in **Portal → Admin → Creators** (`/portal/admin/creators`).

Follow the complete [Self-Hosted Deployment Guide](docs/deployment.md) for full commands, outbound firewall destinations, [estimated Azure cost](docs/deployment.md#estimated-azure-cost), Day-2 admin operations, and clean-up.

### Option B — End User (Connect Your Workstation)

![Register your Twin, connect your computer, then add the bot to Teams.](docs/images/setup.svg)

**Prerequisites:** Your organization's TwinX Portal URL, [Git](https://git-scm.com/downloads), and [Node.js 24+](https://nodejs.org/). Setup installs `@github/copilot` locally (requires a GitHub Copilot subscription or BYOK provider). **No Azure CLI or Azure subscription is required.**

1. **Register your Twin in Portal:** Sign in to your organization's `/portal`, select **Register bot**, choose a name and icon, and select **Create bot → Download zip**. Keep the `.zip` private and do not unzip it.
2. **Build, start, and sign in locally:**

```bash
git clone https://github.com/microsoft/TwinX.git
cd TwinX/twin-main
npm run setup
node dist/index.js start
```

   - If `npm run setup` reports you are signed out of Copilot, run `node dist/index.js login` and confirm with `node dist/index.js login --check`.
   - Open the Console URL printed in the terminal (default `http://127.0.0.1:7321`), import the `.zip` from step 1, and click **Sign in** with your work account (or run `node dist/index.js auth login` in another terminal) until status shows **Connected**.
3. **Add your Twin to Teams:** In Microsoft Teams, go to **Apps → Manage your apps → Upload an app → Upload a custom app**, upload the same `.zip`, click **Add → Open**, and send your first message.

<details>
<summary>Screenshots: Portal registration & Local Console</summary>

<p><strong>Portal bot registration:</strong></p>
<img src="docs/images/portal-bot-register.png" alt="TwinX Portal: enter a display name, choose an icon and select Create bot." width="720">

<p><strong>Local Console (<code>http://127.0.0.1:7321</code>):</strong></p>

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

---

## Architecture

![Two-way message path: Teams, the organization's relay, the computer running the agent and local tools, and the configured model service.](docs/images/route.svg)

- **Gateway & Portal (`twin-relay`):** Bridges Microsoft Teams Bot Framework traffic to each user's outbound `/twin` WebSocket and provides self-service bot management.
- **Local Runtime (`twin-main`):** Executes Copilot SDK sessions on the owner's workstation with OS sandboxing, local SQLite storage, and a loopback-only Console (`127.0.0.1`).
- **Optional Extensions:** Deploy `twin-peer-service` for A2A Twin-to-Twin collaboration or `twin-identity-provider` to scale Managed Identity attachments beyond a single App Service.

Read the full **[Architecture Overview](docs/architecture.md)** for deployment & custody diagrams, ordered 6-hop / 12-hop message flows, secretless authentication chain, local security boundaries, and protocol compatibility.

---

## Documentation

| Role / Goal | Recommended Guides |
| --- | --- |
| **Organization Admins** | [Self-Hosted Deployment Guide](docs/deployment.md) · [Day-2 Admin Operations](docs/deployment.md#day-2-admin-operations) · [Optional Services](docs/deployment.md#optional-services) · [Troubleshooting](docs/troubleshooting.md) |
| **Architects & Security Reviewers** | [Architecture Overview](docs/architecture.md) · [Security Policy & Sandbox Scope](SECURITY.md) · [Responsible AI Transparency FAQs](TRANSPARENCY_FAQ.md) · [Wire Protocol](protocol/README.md) |
| **End Users** | [User Handbook](twin-relay/handbook/feature-guide.md) · [Get Started](twin-relay/handbook/get-started.md) · [Access & Credits](twin-relay/handbook/access-and-credits.md) · [Skills](twin-relay/handbook/skills.md) · [Connected Tools](twin-relay/handbook/extend-your-twin.md) · [Updates](twin-relay/handbook/updates-and-maintenance.md) |
| **Contributors** | [Contributing & Local Development](CONTRIBUTING.md) · [Local Agent CLI (`twin-main`)](twin-main/README.md) · [Cloud Relay (`twin-relay`)](twin-relay/README.md) |

### Repository Structure

| Path | Description |
| --- | --- |
| [`twin-main/`](twin-main/README.md) | Local per-user agent runtime, Copilot SDK/CLI orchestrator, guardrails, loopback Console, and SQLite persistence |
| [`twin-relay/`](twin-relay/README.md) | Single-tenant Bot Framework bridge, `/twin` WebSocket relay, Portal (`/portal`), and bundled user [Handbook](twin-relay/handbook/feature-guide.md) |
| [`protocol/`](protocol/README.md) | Shared TypeScript `.d.ts` wire and onboarding contract definitions |
| [`twin-peer-service/`](twin-peer-service/README.md) | Optional self-hosted Peer directory and A2A v1.0 collaboration service |
| [`twin-identity-provider/`](twin-identity-provider/README.md) | Optional self-hosted Managed Identity token broker |
| [`docs/`](docs/architecture.md) · `scripts/` | Architecture overview, deployment guide, admin troubleshooting, and public lockfile verifier |

---

## Security, Responsible AI & Support

- **Security reporting:** Do **not** open public issues for exploitable vulnerabilities or authorization bypasses. Report privately through MSRC as described in [SECURITY.md](SECURITY.md).
- **Responsible AI & human oversight:** Review outputs, audience, and permissions before sharing or approving consequential actions. See [TRANSPARENCY_FAQ.md](TRANSPARENCY_FAQ.md).
- **Data & telemetry:** TwinX sends **no telemetry or user content to Microsoft**. Organizations may optionally attach their own Azure Application Insights instance to their self-hosted `twin-relay`.
- **Community support:** Search or open sanitized bug reports and feature requests via [GitHub Issues](https://github.com/microsoft/TwinX/issues) or [GitHub Discussions](https://github.com/microsoft/TwinX/discussions). See [SUPPORT.md](SUPPORT.md).

---

<a id="contributing"></a>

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