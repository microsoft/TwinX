> **AI can make mistakes. Twin works with your context, data and access. Use it carefully and check important actions before they happen.**

## Before you share your bot

You choose where to add your Twin. Don’t share your bot package broadly.

1. **Check the audience.** Don’t add the bot to a channel or group chat anyone in your organization can join or read. All members can see replies posted there, even if they can’t use the bot.
2. **Check permissions.** In **Console → [Access & credits](/portal/guides/access-and-credits)**, check who can use the bot and which tools they can run. Review which local files those tools can read.
3. **Would you share your private notes with everyone here?** If not, restrict the bot’s access to them before adding it. A reply could quote those notes.

## Owner and non-owner

Twin checks who sent each message and treats the owner and other people differently. This helps prevent others from using your permissions or getting private data through your bot.

## Keep credentials out of chat

TwinX blocks recognizable plaintext credentials in incoming Teams text, quotes, links and commands before model processing. Delete the message, rotate exposed credentials and resend with `[redacted]`. Images and files aren't scanned. Use organization-wide Teams DLP such as Microsoft Purview for proprietary formats.

## Risky requests and blocking

When risk protection is enabled, Twin records risky requests from non-owners. Their risk score increases with these requests. Once it reaches the threshold, Twin blocks that person across this bot's chats and channels. Resetting a score doesn't unblock or allow anyone.

To manage admission, roles, caller tool permissions and recorded credits, see [Access and credits](/portal/guides/access-and-credits).

## Pending tool permission approvals

When a managed Copilot permission rule requires human confirmation before a tool runs, Twin pauses the operation and shows a decision card to the **bot owner only**:

- **Where you can decide**: In the **local Console** (in the active conversation or test chat above the message box) and as an **owner-private Teams card** in your 1:1 chat, group chat, or channel thread (never visible to other participants, and never sent into another person's 1:1 chat).
- **Available choices**: **Allow once** (executes only the single displayed operation) or **Deny** (prevents execution). Deciding in either Teams or Console immediately resolves the request and updates the other surface.
- **Defaults and requirements**: Active automatically for main conversations and local test chats (whether or not caller-based external tool permissions are enabled). Requires Copilot SDK `2.0.2` / CLI `1.0.115` or newer; owner-private Teams cards also require a Relay that advertises `native-permission-cards-v1` (older Relays fall back to the local Console without posting a public Teams message).
- **Safe failure**: Restarting, disconnecting, or cancelling a turn clears pending requests without approving them.

## New group chat and channel guardrail setup

When your Twin is added to a new non-1:1 group chat, standard channel, or shared channel and at least one guardrail is off or unset, Twin sends a private setup card to the **bot owner only**:

- **Trigger and fallback**: Adding the bot immediately sends the setup card to your verified Owner 1:1 chat (showing the new space's name, with no public message in that space). If you have not acted on the 1:1 card—or if 1:1 or the add event was unavailable—the first `@bot` mention in that chat or channel delivers a fallback owner-private card there along with a throttled public `@Owner` reminder.
- **Fail-closed gating**: Until you click **Apply selected**, **Ignore for this chat/channel**, or **Ignore & don't ask again**, requests from non-owners and peer bots in that space are paused before running the model or tools. Your own `@bot` messages continue normally. Pre-upgrade conversations are migrated as reviewed and are not gated.
- **Guardrails surfaced (unconfigured items + space controls)**: **AI Reply Check** (this chat/channel or bot-wide, with processing/cost consent), **Tool Policy** (bot-wide preset dropdown: Query read-only, Limited operations, Chat only, All tools, or Off; restarts active workers), **Risk Protection** (bot-wide), **Working Hours** (bot-wide Mon–Fri 09:00–18:00 in host timezone, live immediately), **External AI Credit Limit** (bot-wide monthly presets up to 500,000 credits or custom cap, live immediately), **WorkIQ (M365 access)** for this chat/channel, and **Caller Access Mode** (Block list vs Allow list), plus a Portal Console link for fine-grained rules.
- **Opt-out and requirements**: Clicking **Ignore & don't ask again** sets `guardrailSetupPrompt.enabled = false` in `local-overrides.json`; when all five guardrails are already enabled, Twin stays silent. Owner-private cards require a Relay advertising `owner-targeted-cards-v1` (and `guardrail-setup-cards-v1` for Relay-generated reminders); older Relays degrade fail-safely without posting the private card publicly.

## Command and MCP sandboxing (Copilot Sandbox / MXC)

Twin passes through the GitHub Copilot SDK's native OS-level command sandbox (`SandboxConfig`, `@experimental`), backed by **Microsoft Execution Containers (MXC)** on Windows (`ProcessContainer`), **Seatbelt** on macOS, and **Bubblewrap (`bwrap`)** on Linux:

- **What is confined**: Shell commands and locally spawned stdio MCP servers (`sandboxMcpServers: true` by default when sandbox is enabled), as well as LSP servers (`sandboxLspServers`, default `true`) and extensions (`sandboxExtensions`, default `true`) unless explicitly set to `false`. By default, filesystem writes stay within the active working directory (`addCurrentWorkingDirectory: true`) and system temporary storage (`allowTempStorage: true`), and ad-hoc command bypasses stay off (`allowBypass: false`). Any `requestSandboxBypass` request (including detached commands) is rejected automatically unless `allowBypass: true` is configured, in which case it requires explicit owner approval rather than auto-approval.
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
