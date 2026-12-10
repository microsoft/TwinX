Connected tools let Twin work with Teams messages, documents and other services. They come from MCP servers, which connect a service such as WorkIQ to Copilot.

## Where tools come from

Twin inherits the Copilot setup on its computer and in its starting folder. The starting folder is set in Console > System Prompt > main agent(Default Twin) > Session config > workspaceDir. With enableConfigDiscovery on, Copilot reads both the folder and the machine-global setup. See [Context and control](/portal/guides/context-and-control).

After a new global install, you might need to select Restart Copilot when Twin is idle. An installed tool isn't always loaded in the current session.

## Choose tools for a conversation

Each chat or channel can limit which tools it uses.

1. In the Console, go to Settings > Tools & collaboration > Tools for a conversation.
2. Select the chat or channel.
3. In Capabilities & behavior > MCP tools, select the tools you want.
4. Select Save & Restart when a restart won't interrupt active work.

The built-in WorkIQ connection uses a fixed package version supplied by Twin
(currently `@microsoft/workiq@1.0.1`), rather than following npm's latest version
on each launch. Updating Twin can change that version; a running session keeps
its existing connection until restarted. When Copilot CLI discovers an enabled
WorkIQ plugin or user-global WorkIQ definition in `~/.copilot/mcp-config.json`,
Twin defers to that definition instead of injecting the built-in stdio launcher
(while still enforcing per-conversation disables across all WorkIQ sources).
WorkIQ still requires its usual sign-in and service permissions.

WorkIQ is off by default for all conversations unless you turn it on per
conversation (or enable **WorkIQ default** in Console Settings for new group
chats and channels). If built-in WorkIQ hits a transient initialization
timeout, Twin automatically retries it once in that session before falling back
to WorkIQ disabled. When a startup failure persists (for example due to missing
`npx` or unreachable npm registry), Twin disables WorkIQ for that session and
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

- Reusable workflows: [Skills](/portal/guides/skills)
- Sign-in and connection problems: [Troubleshooting](/portal/guides/troubleshooting)
