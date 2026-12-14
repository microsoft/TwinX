Ask Twin when you want a reminder or a regular cycle — there's no switch to turn on.

## Ask for a reminder or short check

For a one-off reminder or brief in-session check, a relative time works:

> Remind me in 45 minutes to send the rollout notes.

Session timers (`manage_schedule`) are ephemeral — suited for short reminders or temporary in-session checks, but they may not survive restarts (only recent sessions warm on startup, and native timers can stay dormant until the next message).

## Ask for a recurring report or ongoing monitor

For recurring work or ongoing monitoring that must survive restarts (e.g., every 10 minutes with `*/10 * * * *`), use a persistent schedule (`manage_cron_schedule`). Saved in Console > Schedules, it survives restarts. Include:

1. Task and source.
2. Cadence or calendar time and time zone.
3. Destination (see below).

> Every Friday at 16:00 China Standard Time, summarize this week's open bugs from <query link>. Start a new post in this channel.

## Choose where reports go

- Chat: this conversation or thread (default), main chat, or a new thread per run.
- Channel: reply in this thread, or start a new post.

To change the destination later, say so; rewording the task doesn't move it.

## Check, change or cancel

Open **Console > Schedules** to search or filter the Table by status. Switch to **Timeline** for a week or a 24-hour day. Frequent schedules appear separately. Open a schedule to choose a preset or edit its cron expression and preview upcoming runs in local time. Save to apply changes.

You can also ask Twin:

> Move my Friday bug summary to 15:00 and reply in this thread instead.

Schedules run only while the host computer is online. Test now runs for real and posts to the real destination.

## Skip empty runs

A schedule can run an optional script gate before Twin does the work. By default, if the script produces no output or fails, Twin skips the model run. To continue anyway, turn off the matching skip option (empty output or failed script). Each option works on its own. A schedule without a script gate runs normally.

## Suggestions don't schedule anything

Twin may suggest a schedule when a task looks recurring, without creating one. Ask Twin to set it up.
