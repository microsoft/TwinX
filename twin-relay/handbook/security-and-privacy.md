> **AI can make mistakes. Twin works with your context, data and access. Use it carefully and check important actions before they happen.**

## Owner and non-owner

Twin checks who sent each message and treats the owner and other people differently. This helps prevent others from using your permissions or getting private data through your bot.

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
- **Defaults and scope**: Enabled by default on supported hosts (`enabled: true`, `sandboxMcpServers: true`, `failIfUnavailable: false`), with opt-out via `{ "sandbox": { "enabled": false } }` or strict fail-closed enforcement via `failIfUnavailable: true` in `local-overrides.json`. You can set global defaults and layer per-channel-scope or per-conversation overrides under `sandbox.conversations`.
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
        "allowOutbound": true,
        "allowLocalNetwork": false,
        "allowedHosts": [],
        "blockedHosts": []
      }
    }
  }
}
```

- **Host prerequisites and unsupported-host handling**: Before opening or resuming a session with sandbox enabled, Twin checks `client.rpc.sandbox.getHostSupport()`. On hosts missing OS sandbox prerequisites (for example, Windows without `ProcessContainer`/BaseContainer support or Linux without `bwrap` / `slirp4netns` for network namespaces):
  - With `failIfUnavailable: true`, session creation/resume **fails closed** with `SANDBOX_UNAVAILABLE` and the host reason.
  - With `failIfUnavailable: false` (default), Twin logs a warning with the missing host prerequisites and falls back to an unsandboxed session. Partial host capability gaps (such as `network_filtering`, `denied_paths`, or Windows `filesystem_enumeration`) are also surfaced in logs.
- **Activation and boundaries**: Changes to `sandbox` in `local-overrides.json` apply to newly created or restarted conversation workers (and local sub-agents) after restarting Twin. Enterprise managed policy floors (such as `allowBypass: false`) always take precedence in the Copilot runtime. Remote HTTP/SSE MCP servers hosted outside the local machine are not confined by the local OS sandbox, and built-in file tools follow Copilot workspace permissions. Environment credential masking (`sandbox.credentials.envVars`) is opt-in and substitutes sentinels only over HTTPS to configured `injectHosts`.

### Restrict network access for tools

**Sandboxing does not turn off internet access.** If you omit `sandbox.userPolicy.network`, Twin uses the Copilot runtime's policy. Expect outbound access unless your host, configuration or organization restricts it. The example above explicitly allows outbound connections and requests no access to host loopback services. It is not a list of defaults.

To block outbound and host-local connections for sandboxed commands and local stdio MCP servers, replace the `network` object above with `{ "allowOutbound": false, "allowLocalNetwork": false }`. Check conversation overrides and restart Twin. Package downloads, Git fetches, connections to local development servers and online API calls may fail.

If tools need selected destinations, keep outbound access on and set a nonempty `allowedHosts` list. An empty list adds **no** restriction. `blockedHosts` takes precedence. Host rules require platform support; on Windows they also require local network access. Check the [Copilot network settings](https://docs.github.com/en/copilot/how-tos/cloud-and-local-sandboxes/configuring-local-sandbox-settings#configuring-network-settings) for your platform before relying on them.

These settings are not a firewall for the whole workstation or the Relay. The runtime can restrict connections to a remote MCP server, but it cannot control where that server sends data.

## Raw Teams message diagnostics

The local client does not archive raw inbound Teams activities by default. To troubleshoot message parsing, set `TWIN_LOG_INBOUND_PAYLOADS=1` in the environment that starts `twin-main` and restart the client. This applies to all chats and channels handled by that process. Any other value, including `0`, leaves archiving off.

Daily files in `<bot data directory>/inbound-payloads/inbound-YYYYMMDD.jsonl` contain **unredacted** activities, including message text and sender details. Restrict access. After troubleshooting, unset the variable and restart the client. Remove files sooner if your retention policy requires it.

**Even when capture is off**, the client checks this folder at startup and every six hours. It deletes regular archive files whose filename date is more than 14 UTC days old, including files from before the upgrade. Files dated exactly 14 days ago are kept. Cleanup skips links and does not search subfolders.

## Share deliberately

You choose where to add your Twin. Only add it to chats or channels where you are comfortable sharing its replies. Your bot package should not be shared broadly.
