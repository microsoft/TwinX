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

## Owner 1:1 quick setup card

When your verified **Owner 1:1** chat is enabled and an eligible 1:1 setting is off or `interactive`, Twin sends a one-time, **non-blocking** opt-in card (never in non-owner 1:1s, shared chats, or test chats; pre-upgrade chats are backfilled):

- **Trigger & fallback**: Sent on Owner 1:1 enable (bot added, Console, or `/on`). On `NO_THREAD_REF`, Twin retries once asynchronously on your first enabled 1:1 message without delaying the turn.
- **Opt-in choices**: Toggles start **unchecked** and list only off/`interactive` 1:1 options—**WorkIQ MCP**, **GitHub Copilot Connectors**, and **Autopilot mode (Recommended)** (with benefit/risk notice; strictly 1:1-scoped; guardrails stay active). **Apply selected** enables checked items in place; **Keep defaults** suppresses future prompts.
- **Console tips & inheritance**: Bot-wide defaults (**Local Config Discovery**) never change from this card; when `enableConfigDiscovery` is off, the card links to `#/agents/main/default` for Connectors. Persistent per-chat/channel `Agent mode` overrides (`interactive` or `autopilot`) apply to threads and scheduled runs; `/autopilot` and `/plan` stay temporary.
- **Activation & Relay**: **Apply selected** refreshes an idle 1:1 worker immediately (applying Autopilot, or keeping `/plan`/`/autopilot` overrides when only integrations change) or defers until idle. Requires Relay `owner-targeted-cards-v1` and `owner-personal-setup-cards-v1`.

## New group chat and channel guardrail setup

If any guardrail is off or unset when Twin joins a group chat or standard/shared channel, only the **bot owner** receives the setup card.

- **Delivery**: Sent to your verified 1:1 chat naming the space. If still pending, the first `@bot` mention triggers a private card in the space and a throttled public `@Owner` reminder (for Peer-started threads without a cached thread ref, Twin posts a Console reminder and retries once).
- **Fail-closed gating**: Until you click **Apply selected**, **Ignore for this chat/channel**, or **Ignore & don't ask again**, requests from non-owners and peer bots pause before running the model or tools; your own `@bot` messages continue normally. Pre-upgrade conversations aren't gated.
- **Guardrails surfaced**: **AI Reply Check** (On by default; surfaced if off, with consent), **Tool Policy** (Query / Limited / Chat only / All / Off; restarts workers), **Risk Protection**, **Working Hours** (Mon–Fri 09:00–18:00), **External AI Credit Limit**, **WorkIQ (M365)**, **Caller Access Mode** (Block vs Allow list), and collapsed **Advanced: Agent mode (optional)** (defaults to **Inherit bot default**; **Interactive** or **Autopilot** for this space only, with non-owner risk notice; reloads idle workers and defers busy turns), plus a Console link.
- **Opt-out & requirements**: **Ignore & don't ask again** sets `guardrailSetupPrompt.enabled = false` in `local-overrides.json`; when all five guardrails are already enabled, Twin stays silent. Requires a Relay advertising `owner-targeted-cards-v1` (`guardrail-setup-cards-v1` for Relay reminders); older Relays degrade fail-safely without posting publicly.

## Command and MCP sandboxing (Copilot Sandbox / MXC)

Twin passes through the GitHub Copilot SDK's native OS-level command sandbox (`SandboxConfig`, `@experimental`), backed by **Microsoft Execution Containers (MXC)** on Windows (`ProcessContainer`), **Seatbelt** on macOS, and **Bubblewrap (`bwrap`)** on Linux:

- **What is confined**: Shell commands and locally spawned stdio MCP servers (`sandboxMcpServers: true` by default when sandbox is enabled), as well as LSP servers (`sandboxLspServers`, default `true`) and extensions (`sandboxExtensions`, default `true`) unless explicitly set to `false`. By default, main sessions start in `~/TwinX` (auto-created if missing), filesystem writes stay within the active working directory (`addCurrentWorkingDirectory: true`) and system temporary storage (`allowTempStorage: true`), the bot's runtime data directory is excluded via `deniedPaths`, and ad-hoc command bypasses stay off (`allowBypass: false`). Any `requestSandboxBypass` request (including detached commands) is rejected automatically unless `allowBypass: true` is configured, in which case it requires explicit owner approval rather than auto-approval.
- **Defaults and scope**: Sandboxing is enabled by default (`enabled: true`, `sandboxMcpServers: true`, `failIfUnavailable: false`). An explicit `{ "sandbox": { "enabled": false } }` in `local-overrides.json` opts out. You can set global defaults and layer per-channel-scope or per-conversation overrides under `sandbox.conversations`.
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
