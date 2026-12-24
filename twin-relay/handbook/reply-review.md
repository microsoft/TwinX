A separate model checks eligible outgoing replies only, before Twin sends them.

## Default and configuration

On by default with one retry. In Console > Settings > Messages & replies > AI reply review, choose Off and save to disable, or follow the panel's processing and cost approval to customize. The Reviewer model list offers **Follow business session (default)** plus verified Reviewer models and your bot's current main model that are available on your Copilot account. If an upgrade or a main-model change leaves a saved Reviewer model unsupported, cross-model replies are held (`REVIEW_MODEL_NOT_SUPPORTED`) with no Reviewer inference; switch to **Follow business session (default)** or another supported model and save (or turn review **Off**) to recover.

## What it reviews

Exemptions include replies to the verified owner in a 1:1 chat and older sessions not marked for review.

Review cannot guarantee correctness. Read important replies yourself.

The Reviewer does not load your extensions. It denies extension startup requests without treating them as model tool use. A tool attempt by the reviewing model still blocks the draft.

## See a saved review

In your Console, open the relevant conversation and select the message's recorded RAI badge. You'll see the saved details, including the reviewed draft and the reason. If no review was recorded, there's nothing to inspect.

Opening the details doesn't rerun the review. A blocked or incomplete review is different from a delivery failure, where the reply didn't reach Teams for another reason.

## Daily activity summary & post-hoc risk audit (Experimental)

In **Console > Settings > Messages & replies > AI reply review**, you can opt in to **Post-hoc daily activity summary & risk audit** (**Experimental**, off by default).

- **Works even when pre-send AI reply review is Off**: reviews Twin's recorded public replies across shared group chats and channels from the past 24 hours, summarizes what Twin handled in each space, and flags potential inappropriate, sensitive, or unauthorized responses that warrant owner attention.
- **Separate approval**: choose the send time (default `09:00` on the computer running TwinX) and optional audit model. Approve processing and additional Copilot costs, then save. Changing the model requires fresh approval. Turn the audit off and save to stop it.
- **What Copilot receives**: conversation names and IDs, participant names, timestamps, sent replies and preceding Teams messages, which may start up to two hours before the window. TwinX samples up to 20 conversations and 12 messages per conversation within a 48 KiB limit. It uses a separate session with tools and memory disabled. Personal chats and withheld drafts are excluded.
- **Silent on quiet days**: if Twin sent 0 replies and had 0 pre-send review failures across shared group chats and channels in the past 24 hours, no model call is made and no message is sent.
- **Owner-only delivery**: scheduled reports require a connected client and an enabled, verified Owner 1:1. Only this chat receives the digest. Console links work on the computer running TwinX. **View activity & risk history** shows the latest 30 locally saved reports and a separate history of blocked or incomplete pre-send checks. **Run summary now (24h)** uses your saved approval and saves a report locally without sending it to Teams or changing the schedule.
- **Delivery and retries**: TwinX saves the full scheduled report before sending. The Teams digest fits within 24 KiB and prioritizes high risks. If delivery was definitely rejected, TwinX retries the saved report after ten minutes, up to three attempts total, without another model call. If delivery is uncertain, including a timeout or an interrupted send, it won’t resend that day. Check the saved report in Console.
- **Best-effort scope**: post-hoc review inspects recorded visible messages without full tool-call traces, so it complements rather than replaces pre-send review for high-stakes conversations.

## A browser file prevents review

On Windows, `REVIEW_SOURCE_FILES_LOCKED` means that the Reviewer could not copy
a locked source-session file. This is a runtime failure, not a content rejection.
The draft remains withheld.

For browser tasks, choose a separate profile directory outside
`session-state/<id>/files/` before you start the browser. Use an absolute path
in a task-owned directory under your user profile or OS temporary directory.
Keep screenshots and reports in session artifacts, not live browser state.

If this error occurs, ask the task owner to finish or safely close only the
task-owned browser. Do not close shared browsers, delete session history, or
move an active profile. Then request a new reply for a fresh review.
This diagnostic does not authorize automatic resource cleanup or bypass review.
