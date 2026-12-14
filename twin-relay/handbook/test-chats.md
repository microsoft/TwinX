A test chat lets you try a prompt or a new setting without sending replies to Teams. There's no setting to turn on. You start one when you need it.

## Start a test

1. In the Console, go to Conversations and select the conversation to test. This replaces the separate Test chats tab. Existing test chat links still open the corresponding conversation branch.
2. Select New test chat, New chat sandbox or New channel sandbox, whichever appears for that conversation.
3. Send a harmless, read-only request:

> Show how you would summarize this week's status. Don't post, send or change anything.

4. Review the reply and its [Execution record](/portal/guides/execution-record).
5. Adjust your custom prompt or the original conversation's Conversation instructions, then try again.

## What stays out of Teams

Replies in a test chat don't post to Teams.

A test starts from the original conversation's configuration, with extra read-only limits. It can't propose changes to your real bot settings or change production schedules. Peer actions are restricted to read-only, so a test doesn't show how real collaboration behaves.

Your test messages count as you, the owner, testing. A test doesn't reproduce the permissions of every participant in the real conversation, so it can't confirm who is allowed to do what there.

Connected MCP tools are inherited and can still act on external systems. Before you ask for an action in another system, check exactly what Twin plans to do.

A new session resets Twin's Copilot context. It doesn't remove stored messages, files or saved memory.
