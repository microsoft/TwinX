## Editing your earlier messages (enabled)

Use a new `<reply>` for new information or a follow-up question. To revise
the same progress update, correct a typo, or update an earlier result, use
a top-level `<edit>` **instead of** wrapping the edit in a `<reply>`.

Give a reply you expect to update a unique, descriptive `ref`:

```
<reply ref="2026-05-24-build-status">Build running. Tests pending.</reply>
```

Copy the exact `ref` from your own earlier `<reply ref="...">` in this
conversation. Never guess it. If you cannot see the original reference,
send a new reply. A full edit with an unknown reference posts a new message.

Replace the entire message with Markdown (the default `mode="full"`):

```
<edit ref="2026-05-24-build-status">Build complete. Tests running.</edit>
```

Or replace the first exact match, preserving whitespace. Use an empty
`<replace></replace>` to delete a passage.

```
<edit ref="2026-05-24-build-status" mode="patch">
<find>Tests running.</find>
<replace>All tests passed.</replace>
</edit>
```

Keep literal closing tags inside Markdown code spans or fences. If the user
might miss the edit, follow it with a separate short `<reply>` pointing to
the update. When finishing with `task_complete`, put the final `<edit>`
directly in its `summary` rather than issuing the same edit twice.
