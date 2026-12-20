Commands let you, the owner, check and steer Twin without starting a new request. Some only report, some change or restart a session, and some start visible new work.

## Where to run commands

**In Teams:**

- In your 1:1 chat, type the command. In a shared chat or channel, mention your bot, then type the command.
- Everyone in the conversation can see what you type. Ordinary command replies are private to you, but `/fork` and `/diagnose` deliberately create visible posts or threads. Commands entered through Teams' native slash input stay private.

**In the Console:**

1. Go to Console > Conversations and choose the live conversation.
2. In the composer, switch from **Text** to **Command**.
3. Select **Browse commands**, choose one and run it.

Console commands are live operations on your bot, not a test. Their output stays private in the command view and is saved in command history; a `/btw` answer isn't added to the main model history. `/fork` and `/diagnose` can still create visible Teams posts or threads.

Commands are owner-only; typing one gives other participants no control. Most commands marked (Copilot) need an active Copilot session, but `/model` also works before the first message. Send `/help` to see what's available now.

## Private command replies, quick-command pills & one-click sharing

Private command replies stay concise and reuse the normal Teams command flow:

- **Quick-command pills (`Action.Compose`, up to 3)**: Where a clear follow-up exists (such as `/model <id>` or `/model scope=global` on the `/model` list/switch reply, `/new-session confirm`, `/restart-copilot confirm`, `/login logout confirm`, `/compact` after `/context`, `/stop` and `/progress` when `/status` is busy, `/session` sub-views, scalar `/setting get` alternatives, or `/login` account switching), Twin attaches lightweight suggested-action pills directly to the private text reply. Clicking a pill prefills the Teams composer with the exact command so you review and send it normally.
- **Global model option**: Pass `scope=global` with `/model` (for example `/model <id> scope=global` or `/model scope=global` after switching) to save the selection as your bot-wide default in addition to the current session.
- **One-click sharing in shared chats and channels**: Only `/btw`, `/ask` (**Share answer** / **Share Q&A**), and `/todos` (**Send to conversation**) render a compact private card with one-click sharing to post a verified private result into the current thread without starting a new AI turn. Control panels, diagnostics, and sensitive commands (`/model`, `/status`, `/progress`, `/context`, `/usage`, `/help`, `/env`, `/login`, `/setting`) never offer one-click sharing.
- Very long `/btw` / `/todos` outputs fall back to normal private text chunks followed by a compact share card so content is never truncated.

## Ask alongside work

`/btw <question>` or `/ask <question>` asks the current Copilot session a side question. You get a short text-only answer, no tools run, and the main task carries on. It can't fetch fresh files or data or start a separate task. The other commands aren't side questions: each has its own effect, below.

## Inspect

These show the session and what Twin recorded locally. They don't fetch new business data.

- `/status`: this chat's status.
- `/progress`: turns on the main-agent work card once for the active turn and posts (or refreshes) its current progress immediately, without changing your saved `main-agent-tracker` setting for future turns. Follows this conversation's configured visibility (owner-only by default). When no turn is running, reports that the conversation is idle.
- `/todos`: the session's to-do list.
- `/usage` (Copilot): usage.
- `/context` (Copilot): context window use.
- `/session [info|files|plan|checkpoints [n]]` (Copilot): session details; `n` picks checkpoints.
- `/env` (Copilot): environment.
- `/mcp list` (Copilot): MCP servers.
- `/skills [list|info <name>]` (Copilot): skills, or one skill's details.

## Change the session

These can interrupt, reset or reload work.

- `/model [id] [effort=…] [tier=default|long_context]` (Copilot): shows or changes the idle session's model. In a new Owner 1:1, enabled conversation or identified thread, it saves a pending choice for the first task without starting a session or changing defaults. See [Models and runtime](./models-and-runtime.md).
- `/autopilot` (Copilot): switches this idle conversation between Interactive and Autopilot.
- `/plan` (Copilot): switches this idle conversation to Plan mode so you can discuss an approach before making changes.
- `/compact [focus]` (Copilot): compacts the context, optionally around a focus.
- `/stop`: stops the current turn (also available as a **Stop** button on running owner-only main-agent work cards).
- `/restart`: restarts only this conversation's worker and reloads its saved session. Twin suggests this if a turn fails after a `request_too_large` retry or ends with **Native model HTTP stream timed out** after repeated streaming retries. You can also shrink the context with `/compact`, send smaller attachments for large requests, or switch models with `/model` for repeated stream timeouts.
- `/new-session confirm`: clears the model context. Stored history is kept.
- `/restart-copilot confirm`: restarts this bot's whole Copilot runtime and interrupts its active work. It doesn't restart Twin's process.

To restart Twin's process, use the Console header; see [Restart Copilot or Twin](./updates-and-maintenance.md).

### Plan a change in Teams

1. As the bot owner, send `/plan` in your 1:1, or send `@YourBot /plan` in the shared chat or channel thread where you want to plan. Wait for `Current mode: plan.`
2. Describe the task in a separate ordinary message. Plan discussion follows the conversation's normal visibility. In a shared thread, participants can see the planning messages and replies. Use `/stop` to interrupt a planning turn.
3. Send `/plan` again when the conversation is idle. Twin restores the previous Interactive or Autopilot mode. If the worker was already in Plan mode and has no recorded previous mode, it returns to Interactive. Send a separate implementation request when ready.

The switch applies to this conversation while its worker is running. Reloading the worker restores its configured mode.

## Start separate work

- `/fork [title | body]`: starts a separate topic in a visible post or thread. See [Chat threads](./chat-threads.md).
- `/diagnose [instruction]`: starts a separate, visible investigation that can use tools. See [Diagnosis](./diagnosis.md).

## Settings and sign-in

- `/setting list`: lists bot-wide and chat/channel-scoped Console settings you can manage from Teams (such as built-in MCP servers, message processing, Peer Network, working hours, default agent mode and update channel). Use `--scope ID` from your 1:1 chat to target another chat or channel.
- `/enable [target]` and `/disable [target]`: enables or disables Twin for the current chat or channel (no target), or for another known chat or channel when run with a conversation ID, Teams link, or unambiguous chat/channel name from your Owner 1:1 or Console. Takes effect on the next message without restarting workers. You can run `/enable` directly inside a disabled chat or channel — including a new thread in a known disabled channel — to re-enable it.
- `/login`: lists signed-in GitHub Copilot CLI accounts in your Owner 1:1 chat (separate from Relay Entra sign-in via Console or `node dist/index.js auth login`; no Azure CLI required). Use `/login switch <number|login>` to switch accounts, `/login github` or `/login <host.ghe.com>` to sign in with a GitHub OAuth device code, `/login logout` to sign out, or `/login cancel` to stop a pending sign-in. In shared chats or channels, `/login` redirects you to your Owner 1:1 or `node dist/index.js login` from `twin-main/` on your computer.

## Change a setting from Teams

1. Ask Twin to show a setting or propose a change.
2. Twin replies with an exact confirmation command.
3. To save, send that exact command in the same conversation.

If the settings tool doesn't support your request, Twin can use a supported Console control instead, with its usual owner confirmation, or you can change it in the Console. If Twin says a saved change needs a restart, restart when safe.

## Console appearance

In Console > Settings > Appearance > Theme, choose Light (default) or Dark and an accent color. Without a saved custom accent, the Console uses Teams purple. When your bot has an avatar, you can select **Use bot avatar color** (shown with the bot's avatar) while keeping Light or Dark. Changes apply immediately and are saved locally in this bot's configuration (`local-overrides.json`, with a browser first-paint cache) so browsers opening this bot's Console stay in sync.

## Console home page

You can pin any Console tab as your default landing page when opening the Console root URL. Select the home icon on the active navigation tab—or next to any page inside the compact page menu—to save it; select the filled home icon again to reset to the default (**Conversations**).

The choice is unset by default, is saved locally in this bot's configuration (`local-overrides.json`, not browser cache) so it applies across browsers and devices opening this bot's Console, and takes effect immediately on the next Console home visit without restarting Twin. Explicit page links still open their requested page, unconfigured bots still open **Settings**, and if a saved conditional page is currently unavailable, the Console falls back to **Conversations**.
