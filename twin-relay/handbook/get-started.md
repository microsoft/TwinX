## 1. In the Twin portal

- Open the [portal](/portal) → **Register bot**.
- Choose **Display name** and an icon. Read the consent notice, then select **Create bot**.
- On your bot's page, **copy** the install command for your OS.
- Select **Download zip** and save the bot package.

{{ui}}

## 2. On your own computer

- Paste and run the copied command in PowerShell on Windows, or Terminal on macOS/Linux.
- Open a **new terminal on that computer**, then run:

```text
twin start
```

- Open the local URL printed by the command.
- In the local **Settings** page, import the zip you downloaded from the portal.
- Complete any sign-in steps and keep Twin running.

### Stop or restart only when idle

Run `twin stop --if-idle` or `twin restart --if-idle` on the computer running
Twin to avoid interrupting an active main conversation turn. The check runs
once: exit `0` means the action proceeded, and exit `3` means a busy target
was skipped. Queued work, sub-agents and upcoming schedules do not block it.

If a live target has no bound port, or the workload request fails, exceeds
five seconds, or lacks a valid non-negative main-turn count, the command
exits `1` without stopping or restarting that target. Retry after startup or
connectivity recovers. Only an explicit HTTP `404` from an older client's
workload endpoint permits proceeding with a warning and no idle check.
An older endpoint that responds successfully but omits the count is rejected.
Without `--if-idle`, stop/restart does not perform this check.

## 3. In Microsoft Teams

- [Add the same zip to Teams](/portal/guides/add-to-teams).
- Mention your bot and try a small task.

No **Register bot** option? Ask a portal admin for creator access.

## 4. Optional: work with other owners' Twins

See [Twin-to-Twin collaboration](/portal/guides/peer-collaboration).
