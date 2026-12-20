## 1. In the Twin portal

- Open the [portal](/portal) → **Register bot**.
- Choose **Display name** and an icon. Read the consent notice, then select **Create bot**.
- Select **Download zip** and save the bot package.

Search **Your bots** by name or machine. **Enabled** doesn't mean online.
**Set up** and **Setup guide** open instructions, not an automatic repair.

- Switch bots in the sidebar (expand **Your bots** on phones). Choose **+** to register and **More icons** to search presets.
- Expand **Bot info** for IDs and versions or **Manage bot** for availability and history. In **Admin → Bots**, expand **Identity & auth** for creation date and identity refresh.
- **Light** (default) or **Dark** applies across the signed-in Portal in this browser. Open your account menu for navigation and sign-out.

## 2. On your own computer

Clone and build the source-only TwinX client (requires Node.js 24+; `npm run setup` runs `npm ci`, `npm run build`, and checks Copilot CLI sign-in):

```text
git clone https://github.com/microsoft/TwinX.git
cd TwinX/twin-main
npm run setup
node dist/index.js start
```

- On Linux (including WSL), install **Node.js 24+** (matching `.node-version`) — default Ubuntu/Debian `apt` packages ship an older Node version; use NodeSource `setup_24.x`, `nvm`, or `fnm`.
- Open the local URL printed by the command (`http://127.0.0.1:7321`). On WSL, Twin opens the local URL in your Windows browser automatically when Windows interop is enabled; on headless Linux, open the printed URL manually (or set `TWIN_NO_OPEN=1`).
- On the onboarding screen, import the zip downloaded from the portal.
- Complete native Microsoft Entra sign-in in Console (or run `node dist/index.js auth login`; no Azure CLI required), confirm GitHub Copilot CLI sign-in (`node dist/index.js login --check` or `node dist/index.js login`), and keep Twin running.
- If your organization distributes an offline client `.zip` built via `npm run pack:client`, see [Updates and maintenance](./updates-and-maintenance.md#upgrade-twinx) for installing/upgrading via `upgrade --from <zip>`.

### Stop or restart only when idle

From `twin-main/` on the computer running Twin, run `node dist/index.js stop --if-idle` or `node dist/index.js restart --if-idle` to avoid interrupting an active main conversation turn. The check runs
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

- [Add the same zip to Teams](./add-to-teams.md).
- Mention your bot and try a small task.

No **Register bot** option? Ask a portal admin for creator access.

## 4. Optional: work with other owners' Twins

See [Twin-to-Twin collaboration](./peer-collaboration.md).
