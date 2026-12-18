These settings choose the model Twin's main sessions use, how much Twin does on its own and how sessions launch. They're in Console > Settings > Model & agent and apply to this bot.

## Where a choice applies

| Scope | Where |
| --- | --- |
| This bot's main sessions | Console > Settings > Model & agent |
| One chat or channel | Console > Conversations > select it > Capabilities & behavior > Model |
| One conversation (current session only) | `/model` and `/autopilot` commands |
| One chat or channel's background and tools | See [Context and control](/portal/guides/context-and-control) |

## Model, context and thinking

1. Go to Console > Settings > Model & agent > Model & runtime.
2. Choose a Main model. Where the model and your account support them, also choose Context tier and Thinking effort. Some models manage context and thinking themselves.
3. New or reloaded main sessions use the saved choice. A running session keeps its loaded values until it's reloaded, so select Restart Copilot when it's safe (see [Updates and maintenance](/portal/guides/updates-and-maintenance)).

When you change Thinking effort back to the model default, sessions that inherit it drop the previous effort on reload. You keep the conversation history.

The card doesn't check the running session, so a saved choice doesn't prove what's running. Try a change in a [test chat](/portal/guides/test-chats) first.

The saved main model (or a chat/channel model override) takes precedence over a selected Copilot agent's model.
An agent change keeps an explicit session choice from `/model`, including
after a worker reload. If no main model, chat/channel override or session override is set, the agent can
choose its own model. This does not change model selection for sub-agents.

### Override for one chat or channel

1. Go to Console > Conversations and select the chat or channel. For a channel, open **Channel settings**; for a grouped 1:1 chat, open **Chat settings**.
2. Open **Capabilities & behavior > Model**.
3. Leave **Model** blank to inherit this bot's default model, context tier and thinking effort (or override only tier/effort for that default model). Choose a specific **Model** to override it for this chat or channel; unset **Context tier** and **Thinking effort** then use that model's own defaults instead of inheriting options from the bot default model.
4. Select **Save** so new sessions use the choice, or **Save & Restart** to apply it to existing sessions in this chat or channel. Other chats and channels aren't affected.

Channel threads, chat threads and [test chats](/portal/guides/test-chats) inherit their chat or channel Model setting.

Send `/model` to see the target chat or thread, available models and whether your choice is **pending** or **running**. Use only IDs it offers.

Before sending your first message, you can choose a model in a new Owner 1:1, an enabled conversation without a session (including after `/new-session confirm`), or an identifiable thread in an enabled chat or channel. Use `/model <id>`, `/model effort=high`, or `/model tier=default`, alone or together. TwinX saves the pending choice across restarts without starting a session or changing other chats or defaults. The first task starts the session with that choice.

Omitted options inherit the configured settings for the same model. A different model uses its own defaults unless you selected compatible options. Invalid combinations leave your previous choice intact. If TwinX cannot identify the thread, it rejects the command rather than changing the parent chat.

## Agent mode

In Model & agent > Agent mode, choose Interactive (step by step), Autopilot (autonomous execution) or the agent default. New or reloaded main sessions use it; existing workers keep their mode until reloaded.

To switch only the current conversation, send `/autopilot` while it's idle. It doesn't start a new session or change the bot default. Neither mode expands permissions or skips required approvals.

## Starting folder

The starting folder, workspaceDir, is where main sessions begin and which local Copilot configuration they discover. Set it from the Advanced session settings link on the Model & runtime card. For details, see [Context and control](/portal/guides/context-and-control).

## Launch options

Model & agent > Launch controls **Main session launch**: **Headless** (default, recommended) or **Attended (debug only)** for main sessions on this host.

- **Headless** runs in the background on your computer with full Twin orchestration and guardrails.
- **Attended** opens a visible local Copilot terminal window for interactive debugging only. It is **not recommended for routine use, especially in shared group chats or channels**, and requires confirming a warning dialog when enabled; Console also displays a persistent top warning banner while it is active.
- While main-session Attended mode is enabled, new/reloaded main sessions intentionally skip **External tool permissions (`ExternalToolGate`)**, **Open / Guarded steering** (messages run in sequential FIFO order), and **Outbound Reviewer** (AI reply checks and rejection retries). Inbound conversation access rules (enabled toggle, allowlist / blocklist), local terminal process checks, and basic FIFO turn queueing remain active. New sessions use the saved choice; use **Restart Copilot** to apply changes to existing sessions. Other bots are unchanged.
