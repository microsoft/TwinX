Connected tools let Twin work with Teams messages, documents and other services through MCP servers such as WorkIQ.

## Where tools come from

Ambient configuration discovery (`enableConfigDiscovery`) is **off by default**. Built-in Twin tools, explicit `skillDirectories` / `instructionDirectories`, and per-conversation built-in MCP servers (such as WorkIQ) work without it. Turn on **Config discovery** (`enableConfigDiscovery: true`) in `Console > System Prompt > main agent(Default Twin) > Session config` (and restart Copilot) only if you want Twin to inherit Copilot's machine-global `~/.copilot/` setup, marketplace CLI plugins, starting-folder (`workspaceDir`) configs, or GitHub Copilot Connectors. See [Context and control](./context-and-control.md).

Marketplace plugins enabled in the same Copilot CLI profile (`copilot plugin list`, `copilot mcp list`) work in Twin when `enableConfigDiscovery` is on, after **Restart Copilot** when idle; App-only plugins aren't imported. Twin does not auto-enable persistent MCP OAuth token storage (`oauthTokenStorage: 'persistent'`), keeping Copilot SDK's default in-memory token storage.

### GitHub Copilot Connectors

Cloud MCP services already connected in **GitHub Copilot App** (such as Azure DevOps, Atlassian Rovo, Figma or Slack) can reconcile into default-profile sessions on the first turn without extra sign-in once explicitly opted in.

- **Defaults & toggle:** Off by default across all conversations, including verified **Owner 1:1** chats (existing Owner 1:1 chats without an explicit setting also default to off after upgrading). Requires **Config discovery** (`enableConfigDiscovery: true`) in the default Copilot profile. Opt in per space in **Console > Conversations > Capabilities & behavior > MCP tools** (**GitHub Copilot Connectors**), then **Save & Restart** (or `/restart` after changing Connections in Copilot App).
- **WorkIQ & isolation:** Twin suppresses any projected cloud Work IQ Connector fail-closed so per-chat WorkIQ disables, built-in SHA-512 WorkIQ, and tool allowlists always apply. Connectors use your GitHub/service identity—enable them only in trusted shared spaces and check non-owner permissions in **Access**. Test chats, managed children and custom profiles don't project Connectors.

## Choose tools for a conversation

Each chat or channel can limit which tools it uses:

1. Open **Console > Settings > Tools & collaboration > Tools for a conversation** and select the chat or channel.
2. Under **Capabilities & behavior > MCP tools**, choose the servers and tools you want, then select **Save & Restart** when safe.

Select **WorkIQ** to pick individual tools. Only search, read and discovery tools are checked by default. Enable `accept_eula`, `get_debug_link`, writes or recipes only if needed. **Save** applies on the next worker start; test chats inherit their base selection.

Twin uses its built-in WorkIQ instead of a same-name plugin or global server, installing `@microsoft/workiq` on demand from a SHA-512-verified npm lockfile on the first enabled session and reusing it until bundled files change.

WorkIQ is off by default unless enabled per conversation (or via **WorkIQ default** in Console Settings). On a transient initialization timeout, Twin retries once before disabling WorkIQ for that session. When a startup failure persists, Twin preserves the sanitized error details and surfaces one warning (suppressing identical repeat warnings across worker restarts until the error changes or WorkIQ connects) so the conversation continues normally. For transient or npm/network failures, send `/restart` to reload when ready. When the OS command sandbox confines MCP servers (`sandboxMcpServers: true`) and a policy restriction (such as denied paths or `allowOutbound: false`) causes the failure, restarting under the same policy will repeat it—either keep the sandbox policy and disable WorkIQ in the conversation's **MCP tools** (or **Settings > WorkIQ default** for new conversations), or intentionally adjust global `sandbox` / per-conversation `sandbox.conversations` in `local-overrides.json` and restart Twin after reviewing the security impact. Pending sign-in or EULA acceptance doesn't disable WorkIQ.

## Ask with a source and an output

Give Twin the link and desired output:

> Read <Teams thread link> and <document link>. Then draft a three-paragraph status update for my manager.

Tools never bypass data permissions; Twin reads only what the tool can access.

## Related topics

- Reusable workflows: [Skills](./skills.md)
- Sign-in and connection problems: [Troubleshooting](./troubleshooting.md)
