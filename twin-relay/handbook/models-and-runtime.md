These settings choose the model Twin's main sessions use, how much Twin does on its own and where sessions start. They're in Console > Settings > Model & agent and apply to this bot.

## Where a choice applies

| Scope | Where |
| --- | --- |
| This bot's main sessions | Console > Settings > Model & agent |
| One chat or channel | Console > Conversations > select it > Capabilities & behavior > Model / Agent mode |
| One conversation (current session only) | `/model` and `/autopilot` commands |
| One chat or channel's background and tools | See [Context and control](./context-and-control.md) |

## Model, context and thinking

1. Go to Console > Settings > Model & agent > Model & runtime.
2. Choose a Main model. Where the model and your account support them, also choose Context tier and Thinking effort. Some models manage context and thinking themselves.
3. New or reloaded main sessions use the saved choice. A running session keeps its loaded values until it's reloaded, so select Restart Copilot when it's safe (see [Updates and maintenance](./updates-and-maintenance.md)).

When you change Thinking effort back to the model default, sessions that inherit it drop the previous effort on reload. You keep the conversation history.

The card doesn't check the running session, so a saved choice doesn't prove what's running. Try a change in a [test chat](./test-chats.md) first.

The saved main model (or a chat/channel model override) takes precedence over a selected Copilot agent's model.
An agent change keeps an explicit session choice from `/model`, including
after a worker reload. If no main model, chat/channel override or session override is set, the agent can
choose its own model. This does not change model selection for sub-agents.

### Override for one chat or channel

1. Go to Console > Conversations and select the chat or channel. For a channel, open **Channel settings**; for a grouped 1:1 chat, open **Chat settings**.
2. Open **Capabilities & behavior > Model**.
3. Leave **Model** blank to inherit this bot's default model, context tier and thinking effort (or override only tier/effort for that default model). Choose a specific **Model** to override it for this chat or channel; unset **Context tier** and **Thinking effort** then use that model's own defaults instead of inheriting options from the bot default model.
4. Select **Save** so new sessions use the choice, or **Save & Restart** to apply it to existing sessions in this chat or channel. Other chats and channels aren't affected.

Channel threads, chat threads and [test chats](./test-chats.md) inherit their chat or channel Model setting.

Send `/model` to see the target chat or thread, available models and whether your choice is **pending** or **running**. Use only IDs it offers.

Before sending your first message, you can choose a model in a new Owner 1:1, an enabled conversation without a session (including after `/new-session confirm`), or an identifiable thread in an enabled chat or channel. Use `/model <id>`, `/model effort=high`, or `/model tier=default`, alone or together. TwinX saves the pending choice across restarts without starting a session or changing other chats or defaults. The first task starts the session with that choice.

Omitted options inherit the configured settings for the same model. A different model uses its own defaults unless you selected compatible options. Invalid combinations leave your previous choice intact. If TwinX cannot identify the thread, it rejects the command rather than changing the parent chat.

## Agent mode

In Model & agent > Agent mode, choose Interactive (step by step), Autopilot (autonomous execution), Plan or the agent default. New or reloaded main sessions use it; existing workers keep their mode until reloaded.

You can also override **Agent mode** (`Interactive`, `Autopilot`, or inherit the bot default) for a single chat or channel in **Console > Conversations > select it > Capabilities & behavior > Agent mode** (use **Channel settings** for channels or **Chat settings** for grouped 1:1 chats) or under **Advanced: Agent mode (optional)** on a new group chat or channel's guardrail setup card, and apply Console edits with **Save** or **Save & Restart**. Channel threads, chat threads, [test chats](./test-chats.md), and scheduled runs (including `new_post` schedules) inherit their scope's Agent mode. Any previously saved per-chat `plan` override degrades to inheriting the bot default; to keep step-by-step confirmation explicitly in a chat or channel, select `Interactive`.

To switch only the current conversation temporarily, send `/autopilot` or `/plan` while it's idle. It doesn't start a new session or change the bot or chat/channel default. Neither mode expands permissions or skips required approvals.

## Starting folder

The starting folder, workspaceDir, is where main sessions begin and which local Copilot configuration they discover. Set it from the Advanced session settings link on the Model & runtime card. For details, see [Context and control](./context-and-control.md).
