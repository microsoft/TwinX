> **AI can make mistakes. Twin works with your context, data and access. Use it carefully, follow your organization’s security and privacy policies, and review sensitive or consequential actions before approving them.**

**Fresh-install defaults:** non-owner admission `Allow list`, non-owner tools `Chat only`, OS sandbox **On** (outbound/local network denied), WorkIQ **Off**, Console loopback-only (`127.0.0.1`).

## Before you share your bot

You choose where to add your Twin. Share your bot package only with intended and authorized users.

1. **Check the audience.** Don’t add the bot to a channel or group chat anyone in your organization can join or read. All members can see replies posted there, even if they can’t use the bot.
2. **Check permissions.** In **Console → [Access & credits](./access-and-credits.md)**, check who can use the bot, which tools they can run, and what data those tools can access, modify or share. Grant only the permissions necessary for the bot’s intended use.
3. **Protect sensitive information.** Would you share your private notes or other confidential information with everyone here? If not, restrict the bot’s access before adding it. A reply could disclose such information to people who do not have access to the original source.
4. **Review access regularly.** Reassess the bot’s permissions and sharing settings when its audience or intended use changes. Remove access that is no longer needed.

## Owner and non-owner

Twin checks who sent each message and treats the owner and other users differently. This helps reduce the risk of others using your permissions or accessing private data through your bot.

These safeguards do not eliminate all risks. Their effectiveness depends on your configuration, permissions and sharing settings.

Report suspected unauthorized access, unintended disclosure or other security and privacy issues to your organization’s designated IT, security or privacy team.

## Keep credentials out of chat

TwinX blocks recognizable plaintext credentials in incoming Teams text, quotes, links and commands before model processing. Delete the message, rotate exposed credentials and resend with `[redacted]`. Images and files aren't scanned. Use organization-wide Teams DLP such as Microsoft Purview for proprietary formats.

## Risky requests and blocking

When risk protection is enabled, Twin records risky requests from non-owners. Their risk score increases with these requests. Once it reaches the threshold, Twin blocks that person across this bot's chats and channels. Resetting a score doesn't unblock or allow anyone.

To manage admission, roles, caller tool permissions and recorded credits, see [Access and credits](./access-and-credits.md).

## Pending tool permission approvals

When a managed Copilot permission rule requires confirmation before a tool runs, Twin pauses and shows a decision card to the **bot owner only**:

- **Where you decide**: Local Console (above the message box) and an **owner-private Teams card** in your 1:1 chat, group chat, or channel thread (never visible to others or sent into another person's 1:1).
- **Choices**: **Allow once** (single displayed operation) or **Deny**. Deciding in either Teams or Console updates the other surface immediately.
- **Requirements & safe failure**: Active automatically for main and local test chats. Requires Copilot SDK `2.0.2` / CLI `1.0.115`+; Teams cards require a Relay advertising `native-permission-cards-v1` (older Relays fall back to Console). Restarting, disconnecting, or cancelling clears pending requests without approving them.

## Pending MCP input and app approval prompts (elicitations)

When an MCP tool sends a form-based elicitation prompt in a headless Twin conversation, Twin pauses the tool call and presents it to the **bot owner only**—never auto-approving it, even in Autopilot or when external tool permissions are off:

- **Where to respond**: Local Console (above the message box in active conversations and test chats, supporting single/multi-select, text, number/integer, and boolean fields) and an **owner-private Teams card** (1-click buttons for simple choices, compact inline inputs for small forms, or a Console fallback + **Decline** for complex forms).
- **Persistence warning**: When a tool offers an **Always allow** option, Twin warns that choosing it persists approval beyond the current turn.
- **Safe defaults & failure**: URL-mode (`mode: "url"`) elicitations are declined automatically. Teams cards require a Relay advertising `native-elicitation-cards-v1` (older Relays fall back to Console). Deciding in either surface updates the other; restarting, disconnecting, or stopping a turn cancels pending prompts without accepting them.

## Security Mode (Sandbox / Recommended / All-Up / Custom)

In **Console > Settings > Security** (with an **Overview** summary), choose **Sandbox**, **Recommended**, or **All-Up** (plus automatic **Custom**):

- **Storage**: Maps onto `local-overrides.json` (`sandbox`, `autoEnabledBuiltinMcp`, `messageChecks`), `external-tool-policy.json`, and `main_agent_overrides.enableConfigDiscovery`. Existing `sandbox.conversations`, agent mode, caller access, and per-chat overrides stay intact.
- **Modes**: **Sandbox** (fresh onboard default) enables strict OS Sandbox (`sandboxMcpServers: true`, `allowBypass: false`, `failIfUnavailable: true`, default-deny network), hard-locks off WorkIQ, Connectors, Config Discovery, and Browser/Computer Use, sets shared external tools to `Chat only`, and enables AI Reply Check `On (retry)`. **Recommended** turns OS Sandbox off, enables Config Discovery, keeps shared WorkIQ off (Owner 1:1 opt-in), sets `Limited` external tools (no shell), and keeps AI Reply Check `On (retry)`. **All-Up** turns OS Sandbox off, enables shared WorkIQ and `All tools` (including shell), and turns AI Reply Check `Off` (requires risk confirmation).
- **Hard-lock & idle apply**: Edit **After** values in the 4-column table and click **Apply** when idle (`409 CONVERSATION_BUSY` if busy; idle workers and test chats reload automatically). While OS Sandbox is active for a scope, enabling locked capabilities fails (`409 LOCKED_BY_SANDBOX`) and is suppressed at session assembly. Unattended installs enable AI Reply Check via `defaultedFromSecurityMode: true` without fabricating consent.

## Owner 1:1 quick setup card

When your verified **Owner 1:1** chat is enabled and an eligible 1:1 setting is off or `interactive`, Twin sends a one-time, **non-blocking** opt-in card (never in non-owner 1:1s, shared chats, or test chats; pre-upgrade chats are backfilled):

- **Trigger & fallback**: Sent on Owner 1:1 enable (bot added, Console, or `/on`). On `NO_THREAD_REF`, Twin retries once asynchronously on your first enabled 1:1 message.
- **Opt-in choices**: Toggles start **unchecked** and list only eligible off/`interactive` 1:1 options—**WorkIQ MCP** and **GitHub Copilot Connectors** (hidden while OS Sandbox is active), plus **Autopilot mode (Recommended)** (strictly 1:1-scoped; guardrails stay active). **Apply selected** enables checked items in place; **Keep defaults** suppresses future prompts.
- **Console tips & inheritance**: Bot-wide defaults (**Local Config Discovery**) never change here; when `enableConfigDiscovery` is off, the card links to `#/settings?section=security` for Connectors. Per-chat/channel `Agent mode` overrides (`interactive` or `autopilot`) apply to threads and schedules; `/autopilot` and `/plan` stay temporary.
- **Activation & Relay**: **Apply selected** refreshes an idle 1:1 worker immediately (or defers until idle) and keeps `/plan`/`/autopilot` overrides when only integrations change. Requires Relay `owner-targeted-cards-v1` and `owner-personal-setup-cards-v1`.

## New group chat and channel guardrail setup

When Twin joins a group chat or standard/shared channel with any guardrail unset, only the **bot owner** receives the setup card.

- **Delivery**: Sent to your verified 1:1 chat naming the space (no public post by default). While pending, the first `@bot` mention sends a private card in the space plus a throttled public `@Owner` reminder (or Console reminder on missing thread ref).
- **Optional intro & `@mention` guide**: An unchecked **Send an intro & `@mention` guide** toggle and collapsed editor let **Apply selected** post one welcome message with only an `@<Bot>` button to an enabled space (no private settings; send failures keep saved guardrails; **Ignore** never posts).
- **Fail-closed gating**: Non-owner and peer-bot requests pause before model/tools until you choose **Apply selected**, **Ignore**, or **Don't ask again**; your own `@bot` messages continue. Pre-upgrade chats aren't gated.
- **Guardrails surfaced**: **AI Reply Check** (On by default; consent when off), **Tool Policy** (Query / Limited / Chat only / All / Off; restarts workers), **Risk Protection**, **Working Hours** (Mon–Fri 09:00–18:00), **External AI Credit Limit**, **WorkIQ (M365 — locked off while OS Sandbox is active)**, **Caller Access Mode** (Block vs Allow list), collapsed **Advanced: Agent mode (optional)** (**Inherit bot default**, **Interactive**, or **Autopilot** for this space; reloads idle workers and defers busy turns), and a Console link.
- **Opt-out & requirements**: **Don't ask again** sets `guardrailSetupPrompt.enabled = false` in `local-overrides.json`; when all five guardrails are already enabled, Twin stays silent. Requires Relay `owner-targeted-cards-v1` (`guardrail-setup-cards-v1` for reminders); older Relays degrade fail-safely without posting publicly.

## Command and MCP sandboxing (Copilot Sandbox / MXC)

Twin passes through the GitHub Copilot SDK's native OS-level command sandbox (`SandboxConfig`, `@experimental`), backed by **Microsoft Execution Containers (MXC)** on Windows (`ProcessContainer`), **Seatbelt** on macOS, and **Bubblewrap (`bwrap`)** on Linux:

- **What is confined**: Shell commands and locally spawned stdio MCP servers (`sandboxMcpServers: true` by default when sandbox is enabled), as well as LSP servers (`sandboxLspServers`, default `true`) and extensions (`sandboxExtensions`, default `true`) unless explicitly set to `false`. By default, main sessions start in `~/TwinX` (auto-created if missing), filesystem writes stay within the active working directory (`addCurrentWorkingDirectory: true`) and system temporary storage (`allowTempStorage: true`), the bot's runtime data directory is excluded via `deniedPaths`, and ad-hoc command bypasses stay off (`allowBypass: false`). Any `requestSandboxBypass` request (including detached commands) is rejected automatically unless `allowBypass: true` is configured, in which case it requires explicit owner approval rather than auto-approval.
- **Defaults and scope**: Sandboxing defaults on (`enabled: true`, `sandboxMcpServers: true`; fresh Security Mode installs use strict **Sandbox** with `failIfUnavailable: true` and default-deny network). Switching Security Mode in **Console > Settings > Security** updates `sandbox` in `local-overrides.json` and reloads idle workers. While OS Sandbox is active, WorkIQ, Connectors, Config Discovery, and Browser/Computer Use are hard-locked off. Custom rules and per-conversation exceptions live under `sandbox` and `sandbox.conversations` in `local-overrides.json`.
- **Configuration (`local-overrides.json`)**: Add a `sandbox` object (global settings plus optional per-conversation/per-channel-scope overrides under `sandbox.conversations`):

```json
{
  "sandbox": {
    "enabled": true,
    "sandboxMcpServers": true,
    "failIfUnavailable": false,
    "userPolicy": {
      "filesystem": {
        "readonlyPaths": [],
        "readwritePaths": [],
        "deniedPaths": []
      },
      "network": {
        "allowOutbound": false,
        "allowLocalNetwork": false
      }
    }
  }
}
```

- **Host support**: Before opening or resuming a session with sandboxing enabled, Twin checks `client.rpc.sandbox.getHostSupport()`.
  - If Copilot reports `supported: false`, Twin stops with `SANDBOX_UNAVAILABLE` even when `failIfUnavailable` is `false`. It does not send the message to the model or retry without the sandbox. Check the local client logs for the host reason.
  - If the check is missing or throws, Twin logs a warning and passes the enabled sandbox policy to Copilot by default. Set `failIfUnavailable: true` to block these sessions too.
  - If the host supports the sandbox but lacks individual capabilities (such as `network_filtering` or `denied_paths`), Twin logs a warning and keeps the sandbox enabled.
- **Activation and boundaries**: Changes to `sandbox` in `local-overrides.json` apply to newly created or restarted conversation workers (and local sub-agents) after restarting Twin. Enterprise managed policy floors (such as `allowBypass: false`) always take precedence in the Copilot runtime. Remote HTTP/SSE MCP servers hosted outside the local machine are not confined by the local OS sandbox, and built-in file tools follow Copilot workspace permissions. Environment credential masking (`sandbox.credentials.envVars`) is opt-in and substitutes sentinels only over HTTPS to configured `injectHosts`.

### Restrict network access for tools

**Sandboxed commands and local stdio MCP servers cannot connect outbound or to host-local services by default.** After upgrading, package downloads, Git fetches, API calls and connections to local development servers may fail if you previously relied on implicit access.

In `local-overrides.json`, set only the permissions you need under `sandbox.userPolicy.network`. Global settings apply first, then channel scope, then conversation entries under `sandbox.conversations`. Each field inherits the previous value; both switches start at `false`. Restart the local client after editing.

- **Outbound:** Set `"allowOutbound": true` for public and private network destinations. To limit access, add a nonempty list such as `"allowedHosts": ["api.github.com"]`. A list alone does not enable outbound access. An empty list adds no restriction, and `blockedHosts` takes precedence.
- **Host-local:** Set `"allowLocalNetwork": true` to request access to services on the host, such as loopback. On Windows, host rules and proxying also require this setting, which can permit private-network access. Check [Copilot network settings](https://docs.github.com/en/copilot/how-tos/cloud-and-local-sandboxes/configuring-local-sandbox-settings#configuring-network-settings) for platform limitations.

Use workstation and Azure firewall policies to control outbound traffic from the `twin-main` host process and the Azure Relay respectively. The sandbox can restrict connections to a remote MCP server, but it cannot control where that server sends data.

## Raw Teams message diagnostics

Raw capture is off unless you set `TWIN_LOG_INBOUND_PAYLOADS=1` and restart `twin-main`. It covers all chats and channels in that process, excluding messages blocked by the credential check.

Daily files in `<bot data directory>/inbound-payloads/inbound-YYYYMMDD.jsonl` contain **unredacted** activities, including message text and sender details. Restrict access. After troubleshooting, unset the variable and restart the client. Remove files sooner if your retention policy requires it.

**Even when capture is off**, the client checks this folder at startup and every six hours. It deletes regular archive files whose filename date is more than 14 UTC days old, including files from before the upgrade. Files dated exactly 14 days ago are kept. Cleanup skips links and does not search subfolders.
