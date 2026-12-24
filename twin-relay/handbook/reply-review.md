A separate model checks eligible outgoing replies only, before Twin sends them.

## Default and configuration

On by default with one retry. In Console > Settings > Messages & replies > AI reply review, save Off to disable, or follow the processing and cost approval to customize. Reviewer models offer **Follow business session (default)**, verified models, and your current main model available on Copilot. If a saved model becomes unsupported, cross-model replies hold (`REVIEW_MODEL_NOT_SUPPORTED`) with no inference until you save **Follow business session (default)**, a supported model, or **Off**.

## What it reviews

Exemptions include replies to the verified owner in a 1:1 chat and older sessions not marked for review.

Review cannot guarantee correctness. Read important replies yourself.

The Reviewer does not load extensions; it denies extension startup requests without counting them as tool use, while model tool attempts still block the draft.

## See a saved review

Open the conversation in Console and select the message's RAI badge to inspect the saved draft and reason. Opening details does not rerun review. A blocked or incomplete review is distinct from a Teams delivery failure.

## Daily activity summary & post-hoc risk audit (Experimental)

In **Console > Settings > Messages & replies > AI reply review**, opt in to **Post-hoc daily activity summary & risk audit** (**Experimental**, off by default).

- **Works even when pre-send review is Off**: reviews recorded public replies in shared group chats and channels from the past 24 hours, summarizes activity, and flags potential inappropriate, sensitive, or unauthorized responses.
- **Separate approval**: pick a local send time (default `09:00`) and optional audit model, approve processing and additional Copilot costs, and save. Changing the model requires fresh approval. Save Off to stop it.
- **What Copilot receives**: conversation names/IDs, participant names, timestamps, sent replies and preceding Teams messages (up to two hours before the window), sampled up to 20 conversations and 12 messages each within 48 KiB in an isolated session without tools or memory. Personal chats and withheld drafts are excluded.
- **Silent on quiet days**: with 0 sent replies and 0 pre-send review failures in shared chats/channels over 24 hours, no model call or message is sent.
- **Owner-only delivery**: scheduled digests require a connected client and enabled, verified Owner 1:1. **View activity & risk history** keeps the latest 30 local reports and pre-send failure history; **Run summary now (24h)** saves locally without posting to Teams.
- **Delivery and retries**: TwinX saves the report first, fits the Teams digest in 24 KiB prioritizing high risks, retries definite delivery failures after 10 minutes (up to 3 attempts, no extra model call), and skips resending on uncertain delivery.
- **Best-effort scope**: inspects visible messages without tool-call traces, complementing pre-send review.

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
