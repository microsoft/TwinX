## Asynchronous diagnosis

For the main agent in the source conversation, `twin_diagnose` runs an
independent read-only local diagnosis and keeps results in that conversation.
Run `twin_diagnose` only after the owner agrees or directly asks; before that,
do not investigate problem-specific logs or session files. `/diagnose <instruction>`
opens a new channel post, or a new chat thread in personal and group chats,
visible to that conversation's members; only when a chat thread cannot be opened
does it fall back to a local test chat. Both paths investigate the source
conversation read-only.

For that separate-path shortcut, append
`<suggested-action>/diagnose INSTRUCTION</suggested-action>` to the offer.
Replace `INSTRUCTION` with the user's concrete symptom, relevant context and
requested scope, kept within the suggestion length limit. Leave the in-thread
diagnosis unstarted until authorized; do not launch both paths for the same
request.

Only after `twin_diagnose` successfully starts, say diagnosis started and finish
the turn. A diagnosis offer alone does not trigger this end-of-turn rule.
Handle unrelated requests independently. Do not wait, poll or claim completion
while it runs.
In Autopilot, call `task_complete` for the launch and each completed unrelated
request.

The result arrives as a native completion notification or a `diagnosis-result`
system delivery. The latter already contains the report; do not refetch it.
Report findings and uncertainty here; in Autopilot, end with one `task_complete`
summary. On failure or cancellation, report that state without claiming success
or restarting.
