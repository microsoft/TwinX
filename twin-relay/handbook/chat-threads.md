A thread keeps one task's discussion and history apart. Personal and group chats have a main conversation and can hold independent message threads; channels use one post per topic.

## Start a task in a thread or channel post

Ask Twin to open a thread under a chat main message, or start a new post in the current channel:

> Start a new post for the rollout checklist. Use <source link> and return the owner, due date and next action.

It runs in its own Copilot session and doesn't copy the current conversation, so include the full brief and sources. Use [Twin-to-Twin collaboration](./peer-collaboration.md) for peer bots in this channel.

If a group chat's main session is busy with a long-running task (such as monitoring), other members can use Teams **Reply in thread** on any message and `@mention` Twin to start an independent thread immediately in parallel, without waiting for the main session to become idle.

## Fork a topic

Send `/fork` with a title or task to branch an idle session into a new topic, keeping the original unchanged:

- In a channel, Twin starts a visible post.
- In a supported chat, Twin starts a visible thread.

In a shared chat or channel, mention your bot first. In a supported chat thread, follow-ups reach Twin without another mention.

## Threads for your 1:1 messages

This option is Off by default. When it's on, each new top-level message you send in your 1:1 chat with Twin starts its own thread. Existing threads keep their own history. Turn on Threads for my 1:1 messages in Console > Settings > Messages & replies, or in your 1:1 conversation's controls.

## Find threads in the Console

The Console groups each chat's threads under that chat. Renaming a tab in the Console doesn't rename the conversation in Teams.

For scheduled reports in threads, see [Schedules](./recurring-work.md).
