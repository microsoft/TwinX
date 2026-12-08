AI reply review adds a second check before some replies go out. A separate model, with its own policy, reviews eligible outgoing replies before Twin sends them.

## Turn it on

1. In the Console, go to Settings > Messages & replies > AI reply review.
2. Turn it on and follow the panel's processing and cost approval.
3. Choose the review model and policy the panel offers.

## What it reviews

Review applies to eligible outgoing replies only. Some replies are exempt, such as replies to the verified owner in a 1:1 chat and older sessions that weren't marked for review.

Review doesn't check every message, and it doesn't guarantee a reply is correct. For important replies, still read them yourself.

## See a saved review

In your Console, open the relevant conversation and select the message's recorded RAI badge. You'll see the saved details, including the reviewed draft and the reason. If no review was recorded, there's nothing to inspect.

Opening the details doesn't rerun the review. A blocked or incomplete review is different from a delivery failure, where the reply didn't reach Teams for another reason.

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
