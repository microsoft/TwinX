Sometimes you notice a mistake right after you send a request. This setting decides what happens when you send another message while Twin is still working.

## Choose a mode

Go to Console > Settings > Messages & replies > New messages during a reply.

| Mode | What happens |
| --- | --- |
| Steering | Twin can use an eligible correction in the task it's working on. |
| Sequential | Your new message waits until the current reply is finished. |
| Per chat / channel | Each chat or channel uses its own choice. |

When you choose Steering or Sequential here, that choice applies everywhere and overrides the settings for individual chats.

## Choose for one chat or channel

1. In New messages during a reply, select Per chat / channel.
2. Go to Conversations and select the chat or channel.
3. In Capabilities & behavior > Message processing, choose the mode.
4. Your choice saves as soon as you select it, and Message processing saved. appears. You don't need a Save button or a worker restart.

A change applies to messages that arrive after it.

## Example

Example conversation (illustrative, not a real execution record):

> You: Draft release notes for this week's build from <changelog link>.
>
> You (while Twin is working): Leave out internal ticket numbers.
>
> Twin: Here's the draft. I left out internal ticket numbers.

A follow-up message doesn't give Twin any new permissions.

In Steering mode, saving the first message to local history won't delay an eligible correction. A change to the conversation's destination or permissions can still make it wait.

To interrupt work, use **Stop** on the running owner-only progress card or the [stop command](./commands-and-controls.md). Typing `stop` as ordinary text sends a follow-up, not a command.
