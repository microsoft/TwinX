Connected tools let Twin work with Teams messages, documents and other services. They come from MCP servers, which connect a service such as WorkIQ to Copilot.

## Where tools come from

Twin inherits the Copilot setup on its computer and in its starting folder. The starting folder is set in Console > System Prompt > main agent(Default Twin) > Session config > workspaceDir. With enableConfigDiscovery on, Copilot reads both the folder and the machine-global setup. See [Context and control](./context-and-control.md).

Plugins installed from the GitHub Copilot App marketplace can also work in Twin
when they're enabled in the same Copilot CLI profile on this computer. Check
`copilot plugin list` and `copilot mcp list` in that profile. After installing
or enabling a plugin, select **Restart Copilot** in the Console when Twin is idle.
Plugins available only inside the App aren't imported.

When Twin discovers an enabled HTTP or SSE plugin server in the default
profile (not overridden by a built-in server), your **Owner 1:1** session can
reuse Copilot's OS keychain for MCP sign-in. This setting applies to the
session's MCP servers, not just the plugin. Shared conversations, test chats,
managed child sessions and separate profiles don't opt into this shared store.
The service may still require sign-in.

## Choose tools for a conversation

Each chat or channel can limit which tools it uses.

1. In the Console, go to Settings > Tools & collaboration > Tools for a conversation.
2. Select the chat or channel.
3. In Capabilities & behavior > MCP tools, select the tools you want.
4. Select Save & Restart when a restart won't interrupt active work.

Select **WorkIQ** to see individual tools. Only search, read and discovery
tools are checked by default, including for existing chats without a saved
tool list. Select actions individually if needed: `accept_eula` accepts the
license, `get_debug_link` can generate a sharing link, and writes and recipes
can change data. Sign-in and service permissions still apply. **Save** takes
effect on the next worker start. Test chats inherit their base selection.

Twin uses the selected built-in tools instead of a same-name Copilot plugin
or global server. The first enabled session installs `@microsoft/workiq` on
demand using a separate SHA-512-verified npm lockfile. Twin reuses that
installation until the bundled package files change. Normal Twin installation
does not download WorkIQ.

WorkIQ is off by default for all conversations unless you turn it on per
conversation (or enable **WorkIQ default** in Console Settings for new
conversations). If built-in WorkIQ hits a transient initialization
timeout, Twin automatically retries it once in that session before falling back
to WorkIQ disabled. When a startup failure persists (for example due to missing
`npm` or an unreachable registry), Twin disables WorkIQ for that session and
surfaces a warning so the conversation continues normally; send `/restart` to
reload only that conversation's worker when ready. Pending sign-in or EULA
acceptance does not disable WorkIQ.

## Ask with a source and an output

Give Twin the link and the result you want:

> Read <Teams thread link> and <document link>. Then draft a three-paragraph status update for my manager.

A link helps Twin find the right item. Some tools can also search by name when you have permission.

Tools don't bypass data permissions. Twin can read only what the tool can access, and describing a document doesn't give Twin access to it.

## Guild events

Guild posts issue update cards into one conversation.

1. Install the Guild CLI and run its local daemon.
2. In Console > Conversations, select the live conversation. In Capabilities & behavior, check Receive Guild events where offered, then Save & Restart when safe, or Save and restart the worker later.
3. Ask Twin to subscribe to a named Guild issue.

Cards don't enter Copilot's context or trigger a reply. Copy URL gives a secret, token-bearing link; Rotate token invalidates it immediately, so update subscriptions.

## Related topics

- Reusable workflows: [Skills](./skills.md)
- Sign-in and connection problems: [Troubleshooting](./troubleshooting.md)
