Use a schedule when you want Twin to do something later or on a regular cycle. There's no reminder switch to turn on. You ask Twin, and it creates a scheduled action.

## Ask for a reminder

For a one-off reminder or a short timer, a relative time works:

> Remind me in 45 minutes to send the rollout notes.

## Ask for a recurring report

For recurring work, give a calendar schedule. Include:

1. The task.
2. The source to use.
3. The time and time zone.
4. The destination (see below).

> Every Friday at 16:00 China Standard Time, summarize this week's open bugs from <query link>. Start a new post in this channel.

## Choose where reports go

- In a chat: this conversation or thread (the default), the main chat, or a new thread for each run.
- In a channel: reply in this thread, or start a new post.

To change the destination later, say so. Rewording the task doesn't move it.

## Check, change or cancel

Open Console > Schedules to see each schedule's timing and status. You can change or cancel it there, or ask Twin:

> Move my Friday bug summary to 15:00 and reply in this thread instead.

Schedules run only while the host computer is online.

Test now runs the schedule for real and can post to the real destination. Use it only when a real post is acceptable.

## Skip empty runs

A schedule can run an optional script gate before Twin does the work. By default, if the script produces no output or fails, Twin skips the model run, so no empty report is posted. To continue anyway, turn off the matching skip option: one for empty output, one for a failed script. Each option works on its own. A schedule without a script gate runs normally.

## Suggestions don't schedule anything

Twin may suggest a schedule when a task looks recurring. The suggestion doesn't create one. To set it up, ask for it.
