When Twin doesn't behave as expected, you can ask it to investigate locally.

## Ask for a background diagnosis

In the conversation where the problem happened, ask Twin in your own words:

> Diagnose in the background why your last reply missed the attached file.

Twin might ask first. When you agree, or if you asked directly, a separate read-only investigation starts. Twin's immediate reply can arrive before it finishes. Progress and findings come back to the same conversation.

The diagnosis doesn't change code or configuration.

Diagnosis reports stay in your deployment's conversation. TwinX does not offer
product-feedback draft cards, submit issues or email from diagnosis results,
or run a product-feedback follow-up loop.

## Start a separate engineering investigation

As the owner, send `/diagnose` followed by an instruction. This starts a separate investigation, not a quick side answer, and it can use tools. Your original session continues.

- In a channel, it starts a new, visible post.
- In a supported personal or group chat, it starts a visible thread.

Everyone in the conversation can see the opening post and screenshot previews. If the opening card would exceed 28 KB, Twin posts a text header and sends the screenshots as replies in order. For each accepted image over 1 MB, Twin posts a notice instead of a preview. The investigation still receives the original images.

If a chat thread can't be opened, the Client may use a local test chat instead. A header may already be visible in Teams, but Twin won't send separate screenshot replies to the parent chat or post the local investigation results to Teams.

In a channel or shared chat, mention your bot, then type `/diagnose` and a short instruction, for example: `/diagnose Replies in this channel stopped including document links.`

If an investigation is already running, follow it rather than sending the command again. This investigation isn't the read-only background diagnosis, and it doesn't deploy anything.

For connection and sign-in problems, see [Troubleshooting](/portal/guides/troubleshooting). To see what Twin did, open the [Execution record](/portal/guides/execution-record).
