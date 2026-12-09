# TwinX Documentation

Welcome to the **TwinX** documentation hub. Use the sections below to deploy TwinX in your own Microsoft Entra ID tenant and Azure subscription, run and develop locally, troubleshoot issues, or browse the end-user Handbook.

## Deployment & Architecture

- [Self-Hosted Single-Tenant Deployment Guide](external-tenant-deployment.md) — End-to-end Azure & Entra provisioning, deployment, cost estimate, and resource clean-up.
- [Core vs. Optional Components](optional-integrations.md) — What is required for core Teams chat vs. optional Peer Service, Identity Provider, WorkIQ MCP, and Application Insights.
- [Local Development Guide](local-development.md) — Building, running, and testing all packages locally without cloud credentials.
- [Troubleshooting Guide](troubleshooting.md) — Common Entra/Azure RBAC, Teams sideloading, native MSAL sign-in, and Copilot MXC sandbox diagnostics.

## Package References

- [`twin-main/README.md`](../twin-main/README.md) — Local user agent runtime, CLI commands, `local-overrides.json`, MXC sandbox, and loopback Console.
- [`twin-relay/README.md`](../twin-relay/README.md) & [`twin-relay/RUNBOOK.md`](../twin-relay/RUNBOOK.md) — Single-tenant Bot Framework bridge, `/twin` WebSocket relay, Portal, and operations runbook.
- [`protocol/README.md`](../protocol/README.md) — Shared TypeScript `.d.ts` contract definitions between `twin-main` and `twin-relay`.
- [`twin-peer-service/README.md`](../twin-peer-service/README.md) — Optional self-hosted Peer directory and A2A routing service.
- [`twin-identity-provider/README.md`](../twin-identity-provider/README.md) — Optional Entra Managed Identity token broker.

## Governance, Security & Responsible AI

- [SECURITY.md](../SECURITY.md) — Private MSRC vulnerability reporting, self-hosted security boundary, and Copilot MXC sandbox scope.
- [TRANSPARENCY_FAQ.md](../TRANSPARENCY_FAQ.md) — Responsible AI Transparency Note (intended uses, limitations, safety defaults, and human oversight).
- [CONTRIBUTING.md](../CONTRIBUTING.md) — Contribution workflow, CLA, and PR checks.
- [SUPPORT.md](../SUPPORT.md) — Community issue reporting and support policy.

## User Handbook (`twin-relay/handbook/`)

The Portal also bundles these end-user chapters at `/portal/guides`. You can read the source Markdown directly on GitHub:

### Start here
- [How Twin works](../twin-relay/handbook/how-twin-works.md) — Teams to Azure to Copilot on your machine.
- [Get started](../twin-relay/handbook/get-started.md) — Create a bot and connect your computer.
- [Add to Teams](../twin-relay/handbook/add-to-teams.md) — Install your bot `.zip` package in Microsoft Teams.

### Everyday work
- [Find a feature for your task](../twin-relay/handbook/feature-guide.md) — Feature overview across workflows and interaction controls.
- [Context and control](../twin-relay/handbook/context-and-control.md) — Set scope and try changes in a test chat.
- [Chat threads](../twin-relay/handbook/chat-threads.md) — Run tasks in their own thread or fork a topic.
- [Models and runtime](../twin-relay/handbook/models-and-runtime.md) — Choose model, reasoning effort, agent mode, and session launch options.
- [Schedules](../twin-relay/handbook/recurring-work.md) — Run recurring reports and scheduled tasks.

### Collaborate and extend
- [Collaborate with colleagues](../twin-relay/handbook/collaboration.md) — Let teammates work with your Twin safely.
- [Twin-to-Twin collaboration](../twin-relay/handbook/peer-collaboration.md) — Peer collaboration across independent bot owners.
- [Connected tools](../twin-relay/handbook/extend-your-twin.md) — Configure optional MCP tools (such as WorkIQ).
- [Skills](../twin-relay/handbook/skills.md) — Reuse `SKILL.md` workflows from your Copilot setup.

### Replies and interaction
- [Messages during work](../twin-relay/handbook/message-processing.md) — Steering vs. sequential message processing.
- [Commands and controls](../twin-relay/handbook/commands-and-controls.md) — Slash commands and Console controls.
- [Edit earlier replies](../twin-relay/handbook/editing-replies.md) — Configure edits to Twin's own earlier Teams replies.
- [Suggested replies](../twin-relay/handbook/suggested-replies.md) — Prepare next-message drafts without auto-sending.
- [Progress messages](../twin-relay/handbook/process-messages.md) — Control visibility of progress updates in Teams.
- [Receipt reactions](../twin-relay/handbook/receipt-reactions.md) — Configure incoming message acknowledgement reactions.
- [Working hours](../twin-relay/handbook/working-hours.md) — Hold non-allowlisted requests outside configured response hours.
- [AI reply review](../twin-relay/handbook/reply-review.md) — Configure an independent review check for eligible outgoing replies.

### Safety and help
- [Security & privacy](../twin-relay/handbook/security-and-privacy.md) — Owner access, user controls, and sharing scope.
- [Access and credits](../twin-relay/handbook/access-and-credits.md) — Admission, roles, caller tool permissions, and AI credit limits.
- [Test chats and sandboxes](../twin-relay/handbook/test-chats.md) — Try prompts locally without posting to Teams.
- [Execution record](../twin-relay/handbook/execution-record.md) — Inspect recorded tool and session activity.
- [Diagnosis](../twin-relay/handbook/diagnosis-and-feedback.md) — Run local read-only diagnostics or `/diagnose`.
- [Updates and maintenance](../twin-relay/handbook/updates-and-maintenance.md) — Source-based updates, restarts, and Portal bot controls.
- [Troubleshooting](../twin-relay/handbook/troubleshooting.md) — Check connection, sign-in, and task status.
