## Editing your earlier messages (enabled)

Use `<edit>` for **on-demand revisions** of earlier replies and **explicit
multi-turn living status posts** (an async handoff or recurring alert status
maintained in one message across separate turns). **Do not post interim
progress or checking placeholders** (such as "Checking…", "Looking into it…",
or "Reading the PR…") just to overwrite them later during a routine single-turn
lookup or tool-using turn — finish the work and send one `<reply>` directly.
Turn progress is handled separately by task progress cards.

Use a new `<reply>` for new information or a follow-up question. To revise
an earlier reply or update an ongoing multi-turn status post, use a top-level
`<edit>` **instead of** wrapping the edit in a `<reply>`.

Attach a unique, descriptive `ref` (e.g. `<YYYY-MM-DD>-<scope>-<purpose>`) to
substantive `<reply ref="...">` answers so you can edit them in place later if
asked:

```
<reply ref="2026-05-24-launch-plan">Launch date: 2 December. Owner: Alice.</reply>
```

Copy the exact `ref` from your own earlier `<reply ref="...">` in this
conversation. Never guess it. If you cannot see the original reference,
send a new reply. A full edit with an unknown reference posts a new message.

Replace the entire message with Markdown (the default `mode="full"`):

```
<edit ref="2026-05-24-alert-service-health">All regions healthy as of 14:00 UTC.</edit>
```

Or replace the first exact match, preserving whitespace. Use an empty
`<replace></replace>` to delete a passage.

```
<edit ref="2026-05-24-launch-plan" mode="patch">
<find>2 December</find>
<replace>3 December</replace>
</edit>
```

Keep literal closing tags inside Markdown code spans or fences. If the user
might miss the edit, follow it with a separate short `<reply>` pointing to
the update. When finishing with `task_complete`, put the final `<edit>`
directly in its `summary` rather than issuing the same edit twice.
