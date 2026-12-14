The execution record shows what Twin did during a conversation or thread. Use it to check which steps ran or why a reply turned out the way it did.

## Open it

1. In the Console, go to Conversations.
2. Select the conversation or thread.
3. In the details panel, select Execution record.

On a narrow screen, select Details to open the panel.

It's a view. There's nothing to turn on.

## How it differs from other signals

| Signal | What it tells you |
| --- | --- |
| [Receipt reaction](/portal/guides/receipt-reactions) | Twin received your message. |
| [Progress messages](/portal/guides/process-messages) | Updates in Teams while Twin works. |
| Execution record | What Twin did, which you can review afterward in the Console. |

Advanced diagnostics (SDK) is a different view, for technical session details such as loaded skills.

Raw shell output events are streamed live but aren't saved in the SDK event log. At startup and every six hours, the client checks for event files older than 14 days. It can shorten large events and remove history sooner to stay within size limits (8 MiB per daily file, 32 MiB per conversation and 256 MiB overall). This cleanup doesn't delete session snapshots or conversation history.

After a [test chat](/portal/guides/test-chats), check the execution record before you use the prompt in a real conversation.
