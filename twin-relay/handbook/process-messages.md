While Twin works on a longer task, it can post progress messages in Teams. Choose whether to keep them.

## Choose a display

Go to Console > Settings > Messages & replies > Process messages. The card's setting is called Process message display.

| Choice | What you see |
| --- | --- |
| Final reply only | Only the finished reply. |
| Keep progress messages | Progress messages stay in the chat after the reply. |
| Remove progress after completion | Progress appears while Twin works and is removed when the reply is done. |

Twin uses the choice that's set when a turn starts.

## What it controls

This setting controls plain-text progress messages. It doesn't control every structured update Twin can show.

Main-agent work cards are controlled separately under Console > Settings > Messages & replies > Task progress (Preview defaults On; Stable defaults Off; Owner-only by default), and can be overridden per chat, channel, or thread from that conversation's Config tab.
They appear after a quiet stretch (35 seconds with tool work, or 50 seconds without) and collapse when the turn finishes.
Even when main-agent work cards are turned off (or before the initial quiet delay elapses), you can run `/progress` (or click the `/progress` shortcut on a busy `/status` reply) to enable the card once for the current active turn and post or refresh its accumulated progress immediately—without changing your saved setting for future turns.
Running owner-only main-agent cards include a **Stop** button to stop that turn without posting to chat.
Owner-only main-agent cards (including in your 1:1 personal chat) show the schedule name for scheduled runs or a short snippet of the triggering message in the header, falling back to `Main agent` when unavailable; public cards in shared chats and channels keep the generic `Main agent` header so private schedule names or prompts are not exposed.
When a turn finishes, its existing card changes to a terminal status and removes the progress bar and **Stop** button,
including on the first turn in a new channel post. When a later turn posts a newer main-agent card in the same conversation,
earlier completed main-agent cards are removed automatically so only the latest card remains (unfinished, failed, or stopped cards stay). A loading animation alone is not proof that work is
still running; check the Execution record if a card appears stale.

To see what Twin did after the fact, use the [Execution record](./execution-record.md). To know that Twin received your message, see [Receipt reactions](./receipt-reactions.md).
