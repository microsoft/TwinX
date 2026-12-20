| Applies to | Use |
| --- | --- |
| This task | Your request, in its thread |
| One chat or channel | Console > Conversations > select it > Conversation instructions |
| All your chats | Console > System Prompt > Custom prompt (overlay) |

## Bot name, persona and working rules

TwinX uses the configured **Display name** for introductions, or **Twin** if no name is set. You can specify a different introduction or name in your persona or custom prompt. Neither can override truthful AI disclosure, access controls or risk protections.

1. In **Console > Settings > Connection & identity > Bot identity & Portal**, enter a **Bot persona** (up to 4,000 characters) for the role, introduction and tone. Choose **Save persona**. It replaces the default digital-twin introduction on the next turn, including in test chats. **Reset to default** restores that introduction without changing the display name.
2. For working rules and approved sources, open **System Prompt**. It opens `Bot data/custom-main-prompt.md` by default. Save your instructions and select **Full prompt** to inspect the combined result.

The persona (`bot-persona.md`) and custom prompt are local to this bot's data folder and survive updates and **Forget**. Editing the persona works offline; it does not rename the Teams app. Edits to bundled `agents/` files affect all bots sharing the installation and may be overwritten by updates.

## Threads and history

In personal and group chats, ordinary top-level messages can continue a context, but threads keep separate history. With Threads for my 1:1 messages on, each new top-level message you send in your 1:1 chat with Twin starts a separate thread. Channel posts share settings but keep separate history. Continue a task in its thread. To start or fork one, see [Chat threads](./chat-threads.md).

## Chat or channel background

1. In Console > Conversations, select the chat or channel.
2. Open Conversation instructions and add the background.
3. Select Save only, or Save & Restart when safe.

Tool access is separate: Capabilities & behavior > MCP tools. See [Connected tools](./extend-your-twin.md).

## Keep unsaved changes

Manual-save forms show an unsaved indication and ask before you leave with
changes. Choose Cancel to keep editing, or discard to leave without saving.
This covers working folders, launch options, update preferences, conversation
configuration and schedule drafts. Failed saves keep the draft.

Settings search, direct links within Settings and folding sections keep your
input without asking you to discard it. Controls that already save automatically
still do so. Refreshing or closing uses the browser's own warning where supported;
Teams or the browser may suppress it, so save before closing the host app.
Schedule controls are briefly disabled during Save to prevent duplicate creation.

## Starting folder

In Console > System Prompt > main agent(Default Twin) > Session config, set workspaceDir. `enableConfigDiscovery` is off by default; turn it on explicitly only if you want Copilot to inherit that folder's and the machine's global `~/.copilot/` settings (avoid enabling it on untrusted repositories). Changes save automatically; restart the affected worker when safe. For model, agent mode and launch choices, see [Models and runtime](./models-and-runtime.md).

{{ui}}

## Try a prompt safely

In Console > Conversations, open the conversation and select New test chat, New chat sandbox or New channel sandbox. Replies don't reach Teams, but inherited tools can still act, so use a harmless read-only request. A new session resets Copilot context, not stored messages, files or saved memory.

Name, icon, registration: [Get started](./get-started.md).
