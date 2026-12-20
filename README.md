# TwinX

![Another digital you. Your knowledge. Your way of working. You beside your AI twin.](docs/images/summary.png)

https://github.com/user-attachments/assets/702ec896-398c-417c-94df-17389036588f

[English captions (WebVTT)](docs/video/meet-with-twinx.en.vtt)

[Scenarios](#everyday-scenarios) · [Quick Start](#quick-start) · [Make it yours](#make-it-yours) · [Deploy](docs/deployment.md) · [Handbook](twin-relay/handbook/feature-guide.md) · [How to Contribute](#how-to-contribute)

## Summary

**What if your team could ask you a question without interrupting you?**

**TwinX lets you create a personal AI counterpart that runs on your computer.** You choose what to share with your Twin, which tools it can use and when it should ask you first.

Connect your Twin to Microsoft Teams so teammates can ask questions or work with it directly, even when you're away.

## Everyday scenarios

<a id="product-preview"></a>

Alex is preparing a ten-minute demo for her team in Suzhou. Here's how she uses her Twin before Friday.

### 1. Give your Twin a task in a 1:1 chat

Alex starts in private so she can try a few versions before sharing anything.

> **Alex:** Friday at 10 a.m. Suzhou time. I have ten minutes to show the new sign-in flow. Can you plan it and leave time for questions?
>
> **Alex’s Twin:** One minute to explain what changed, seven to walk through sign-in, and two for questions.

### 2. Answer questions in a group chat or channel

Alex [adds her Twin to the channel](twin-relay/handbook/add-to-teams.md), gives her team access and posts the agenda. While she's in a meeting, her teammate Sam asks:

> **Sam:** @Alex’s Twin, can I fit in a password reset demo too?
>
> **Alex’s Twin:** The sign-in walkthrough already has seven minutes. A two-minute reset demo would use all the Q&A time. Want a shorter walkthrough instead?

Everyone can [follow up in the thread](twin-relay/handbook/collaboration.md). The answer comes from the shared agenda, not Alex's private chat.

### 3. Ask a colleague's Twin for help with Twin Peer

The colleague who manages demo accounts has a Support Twin in the same channel. Alex asks her own Twin to coordinate.

> **Alex:** @Alex’s Twin, check with Support Twin about the demo account. What do I need to do before Friday?
>
> **Alex’s Twin:** @Support Twin, is the account ready? Anything Alex should check?
>
> **Support Twin:** It's ready. The first sign-in prompts for a password change.
>
> **Alex’s Twin:** Before Friday, sign in once, change the password, then rehearse in a fresh browser window.

Alex gets a checklist without passing messages back and forth. [Twin Peer](twin-relay/handbook/peer-collaboration.md#set-it-up) is optional. Both Twins need it enabled, and each keeps its own permissions.

<a id="quickstart"></a>

## Quick Start

**Already connected your Twin to Teams?** Open its chat and try [Alex's agenda prompt](#1-give-your-twin-a-task-in-a-11-chat). You can skip installation.

**No TwinX Portal yet?** Your admin needs to [deploy the service on Azure](docs/deployment.md) and allow custom apps in Teams. A personal Microsoft account alone won't work.

### Set up your own Twin

![Register your Twin, connect your computer, then add the bot to Teams.](docs/images/setup.svg)

**Before you start:** Get your organization's Portal link and install [Git](https://git-scm.com/downloads) and [Node.js 24+](https://nodejs.org/). Setup installs GitHub Copilot CLI locally. You don't need your own Azure subscription.

#### 1. Register your Twin

In the Portal, sign in with your work account. Select **Register bot**, choose a name and icon, then select **Create bot → Download zip**.

**Keep the ZIP private.** You'll use it twice: once on your computer, then in Teams. Don't unzip it.

<details>
<summary>See the Portal registration screen</summary>

<img src="docs/images/portal-bot-register.png" alt="TwinX Portal: enter a display name, choose an icon and select Create bot." width="720">

</details>

#### 2. Connect your computer

Open PowerShell or Terminal. Download and build TwinX:

```bash
git clone https://github.com/microsoft/TwinX.git
cd TwinX/twin-main
npm run setup
```

If setup says you're signed out of Copilot, run `node dist/index.js login` and follow the prompts. Then run `node dist/index.js login --check` to confirm you're signed in.

Start TwinX:

```bash
node dist/index.js start
```

Open the Console link printed in the terminal (usually `http://127.0.0.1:7321`). Import the ZIP from step 1 and select **Sign in** with your work account.

Wait for **Connected**. Keep the app running and your computer online so your Twin can reply.

<details>
<summary>Where to find Connected in the Console</summary>

![Local Console showing Connected and a list of chats and channels.](docs/images/local-console.png)

</details>

#### 3. Add your Twin to Teams

In Teams, go to **Apps → Manage your apps → Upload an app → Upload a custom app**. Choose [the same ZIP](twin-relay/handbook/get-started.md), then select **Add → Open**.

**Send your first message:**

> Plan a ten-minute demo. Save two minutes for questions.

You should get an agenda in the chat. Try “Make the intro one minute” to see how your Twin builds on the first answer.

<details>
<summary>Can't sign in or get a reply?</summary>

- **No Register bot or Upload option?** Ask your admin for creator access or permission to upload custom apps.
- **Copilot login check failed?** Follow the [sign-in steps](#2-connect-your-computer) from `twin-main`.
- **No reply?** Keep the computer awake and the app running. Check **Connected** in the Console. In a shared chat, check [access](twin-relay/handbook/access-and-credits.md) and mention the bot by name.

[Troubleshooting](docs/troubleshooting.md) · [All local commands](twin-main/README.md#cli-subcommands)

</details>

<details>
<summary>Upgrade an existing client</summary>

From `twin-main/`, choose the method that matches your installation:

- **Git:** Run `git pull --ff-only`, then `npm run setup` and `node dist/index.js restart --all --if-idle`.
- **Offline:** Use the [client ZIP](docs/deployment.md#part-b--end-user-setup-per-user) and SHA-256 hash from your organization, not the bot ZIP from step 1. Run `node dist/index.js upgrade --from <path-to-zip> --sha256 <hash>`.

</details>

### Make it yours

Alex wants her Twin to answer routine questions without promising changes to the team.

| In the [Console](twin-relay/handbook/context-and-control.md#bot-name-persona-and-working-rules) | Alex's example |
| --- | --- |
| **Bot persona** · your voice | “You're Alex's AI Twin. Give the short answer first.” |
| **Conversation instructions** · shared context | “Friday's demo starts at 10 a.m. Suzhou time. We have ten minutes, including two for questions.” |
| **Custom prompt** · your rules | “Use the shared agenda. Ask me before agreeing to a schedule change.” |

Try a [test chat](twin-relay/handbook/test-chats.md): **“When is the demo? Can we move it to 11?”** The Twin should give the current time and leave the change to Alex.

Replace Alex's example with a question teammates often ask you. What can your Twin answer, and what should it leave to you?

[Choose who can ask and which tools they can use](twin-relay/handbook/access-and-credits.md#caller-tool-permissions) before inviting anyone.

## Architecture

TwinX is open source and self-hosted. Your organization's **relay** carries messages between Teams and your computer. Your Twin calls the model service and uses permitted tools.

![Two-way message path: Teams, the organization's relay, the computer running the agent and local tools, and the configured model service.](docs/images/route.svg)

<details>
<summary>Hosting, authentication and secure defaults</summary>

- **Single tenant:** Your organization operates the Relay and Portal in its own Azure subscription and Microsoft Entra tenant. Microsoft doesn't run a shared TwinX service.
- **Authentication:** The local client connects outbound over an authenticated WebSocket (`/twin`). Azure provisioning uses managed identities, workload identity federation and OAuth-only storage, without long-lived client secrets or storage keys.
- **Fresh installs:** The Console listens only on loopback. Other users need allowlist access and start with Chat only. WorkIQ and ambient config discovery (`enableConfigDiscovery`) are off by default. Copilot command sandboxing is on by default on supported hosts.

[Architecture overview](docs/architecture.md) · [Deployment and costs](docs/deployment.md#estimated-azure-cost) · [Admin operations](docs/deployment.md#day-2-admin-operations) · [Optional services](docs/deployment.md#optional-services)

</details>

## Documentation

| I want to… | Start here |
| --- | --- |
| Use a Twin with my team | [Handbook](twin-relay/handbook/feature-guide.md) · [Collaboration](twin-relay/handbook/collaboration.md) · [Access and permissions](twin-relay/handbook/access-and-credits.md) |
| Extend my Twin | [Skills](twin-relay/handbook/skills.md) · [Connected tools](twin-relay/handbook/extend-your-twin.md) · [Twin-to-Twin collaboration](twin-relay/handbook/peer-collaboration.md) |
| Build or operate TwinX | [Architecture](docs/architecture.md) · [Local development](CONTRIBUTING.md#development-setup) · [Deployment](docs/deployment.md) · [Troubleshooting](docs/troubleshooting.md) |

## Repository Structure

[![CI](https://github.com/microsoft/TwinX/actions/workflows/ci.yml/badge.svg)](https://github.com/microsoft/TwinX/actions/workflows/ci.yml)
[![CodeQL](https://github.com/microsoft/TwinX/actions/workflows/codeql.yml/badge.svg)](https://github.com/microsoft/TwinX/actions/workflows/codeql.yml)
[![Security Scan (MSDO)](https://github.com/microsoft/TwinX/actions/workflows/security-scan.yml/badge.svg)](https://github.com/microsoft/TwinX/actions/workflows/security-scan.yml)
[![License: MIT](https://img.shields.io/badge/License-MIT-blue.svg)](LICENSE)
[![Node.js 24+](https://img.shields.io/badge/Node.js-24%2B-339933.svg)](.node-version)

<details>
<summary>Find a component in the source tree</summary>

| Path | What's inside |
| --- | --- |
| [twin-main](twin-main/README.md) | Local agent, GitHub Copilot SDK/CLI, permissions, Console and SQLite history |
| [twin-relay](twin-relay/README.md) | Teams bridge, WebSocket relay, Portal and Handbook |
| [protocol](protocol/README.md) | Shared TypeScript message definitions |
| [twin-peer-service](twin-peer-service/README.md) | Optional discovery and messaging between Twins |
| [twin-identity-provider](twin-identity-provider/README.md) | Optional managed identity token broker |
| [docs](docs/architecture.md) · [scripts](scripts/) | Architecture, deployment, troubleshooting, setup helpers and lockfile checks |

</details>

## Security, Responsible AI & Support

- **[Review before sharing.](TRANSPARENCY_FAQ.md)** Check the audience, verify facts and confirm important actions yourself.
- **[Local tools](twin-relay/handbook/security-and-privacy.md)** run with your OS privileges. Allowlists don't replace OS or network isolation.
- **[Data and telemetry](TRANSPARENCY_FAQ.md#how-are-privacy-and-telemetry-handled):** Prompts and tool outputs go to the model service. Your organization counts messages without including content or credentials. It can enable Application Insights. The TwinX development team doesn't collect these counts.
- **[Report vulnerabilities privately to MSRC](SECURITY.md)**, never in public issues. [Community support](SUPPORT.md)

<a id="contributing"></a>

## How to Contribute

You don't need to write code to help. If a step in [Quick Start](#quick-start) tripped you up, tell us where you got stuck or suggest clearer wording.

| I want to… | Start here |
| --- | --- |
| Report a bug | [Search existing issues](https://github.com/microsoft/TwinX/issues). If it's new, [share the steps to reproduce it](https://github.com/microsoft/TwinX/issues/new?template=bug_report.yml) and what you expected. |
| Suggest a feature | [Describe the problem](https://github.com/microsoft/TwinX/issues/new?template=feature_request.yml), who faces it and what would help. |
| Improve the docs | Pick a [guide](#documentation). Try the steps, then propose a correction or an example using fictional data. |
| Change the code | Follow the [development setup guide](CONTRIBUTING.md#development-setup). Add a focused test for the behavior you change. |

For docs or code, open a [pull request against `main`](CONTRIBUTING.md#pull-requests). Explain what changed and how you checked it. Keep private chats, personal data and credentials out of examples and screenshots. [Report security issues privately](SECURITY.md).

<details>
<summary>Contributor License Agreement and Code of Conduct</summary>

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
