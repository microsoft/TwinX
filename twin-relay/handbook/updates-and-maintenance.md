Keep Twin current, tidy and reachable. Most settings are in Console > Settings > Updates & maintenance.

## Upgrade TwinX

TwinX is source-only (no remote self-update):

| Path | Commands | Data & launcher |
|---|---|---|
| **Git source** | `git pull --ff-only && npm run setup`, then `node dist/index.js restart --all --if-idle` (`twin-main/`) | `./data/` (or `TWIN_DATA_ROOT`) |
| **Offline `.zip`** | Pack: `npm run build && npm run pack:client` (`-- --with-deps` includes `node_modules`); upgrade: `node dist/index.js upgrade --from <zip> --sha256 <hash>` | `~/.twin/twin-main-<version>/`, keeps `~/.twin/data/`, updates `~/.twin/bin/twin` |

Add `~/.twin/bin` to `PATH` for `twin`; pass `--allow-downgrade` to roll back. Upgrade Relay via `twin-relay/scripts/deploy-external.mjs`.

## Preview defaults

In **Console > Settings > Updates & maintenance**, choose **Stable** (the default) or **Preview** under **Update channel** and select **Save**. This changes defaults for this bot without installing a new build.

A **Preview** badge means the setting defaults to On in Preview and Off in Stable. It does not show the current value. Saved choices, including Off, take precedence.

- **Local chat history** and **Task progress > Main agent** use the new default on the next turn. The badge does not apply to other trackers.

## Update your Teams app package (.zip)

Updating your bot's Teams app package (`.zip`) is separate from local Twin updates above. Local updates don't need a new `.zip`, but Teams only picks up new manifest capabilities or bot name and icon changes after you upload the updated `.zip` in Teams.

Console shows a top banner when Portal has a newer package — after editing your bot's name or icon, after a relay admin enables a newer Teams manifest template, or for an existing bot whose upload isn't confirmed yet.

From the banner (or anytime in **Console > Settings > Updates & maintenance** and **Connection & identity > Bot identity & Portal**):

- Select **Download zip** to get the latest package from Portal.
- Select **Upload steps** for Teams instructions (**Apps** / **Store** > **Manage your apps** > **Upload an app** > **Upload a custom app**, then **Add** or **Update** — no need to remove the existing app first).
- Select **I’ve uploaded** to record that version locally and clear the reminder, or **×** to hide the banner until the next newer package arrives (Settings still shows an update is available until confirmed).

Downloading or importing a bot bundle into Console does not confirm an upload to Teams; only **I’ve uploaded** records that confirmation.

## Disable inactive conversations

Auto-disable inactive conversations is On by default and disables chats and channels after 30 days without activity. Your own Owner 1:1 chat is exempt from automatic inactivity disabling (manual disable still works). To change the policy, set Automatically disable inactive chats and channels and Inactive days, then select Save.

- Activity is what this Twin observed locally: messages, scheduled turns and successful bot posts.
- Twin checks at startup and hourly, and skips running or queued tasks. History is kept.
- To re-enable a conversation, run `/enable` directly inside that disabled chat or channel (or `/enable <target>` from your Owner 1:1), or go to Console > Conversations and select its Enabled control, which shows Disabled — click to enable. This starts a fresh idle window. Turning the policy off doesn't re-enable anything.

## Evict idle conversation workers

Auto-evict idle conversation workers is **On** by default in **Console > Settings > Updates & maintenance** (`Idle conversation workers`). It keeps up to **Max loaded workers** (default **20**, range **1–500**) conversations warm in the background. When more are loaded, Twin unloads the oldest idle ones from memory and the shared Copilot CLI down to the configured cap — both before opening a new conversation and during background checks.

- When loaded workers are at or below **Max loaded workers**, nothing is unloaded. Lower the cap (for example, to **5–10**) if you run many local stdio MCP servers or see high memory/thread usage; raise it only if you frequently switch across many conversations at once.
- Channels and threads remain enabled, and saved Copilot session history stays on disk so unloaded conversations resume automatically on the next message.
- Workers with active turns, queued messages, pending permission approvals, active `manage_schedule` timers, running background sub-agents/tasks, in-flight diagnostics, attached terminals, or active `/plan` / `/autopilot` mode overrides are never unloaded.
- Changes to **Automatically evict idle conversation workers** and **Max loaded workers** take effect immediately after selecting **Save**, without restarting Twin.

## Close idle development terminals

Idle development terminals applies only to local development-agent terminals that Twin tracks, not other terminals on your computer. Preview the list before closing anything, because closing a terminal can interrupt work.

## Restart Copilot or Twin

Both Console header buttons affect only this bot. Save edits and confirm only when nothing important is running.

- **Restart Copilot** restarts this bot's main Copilot sessions and shared runtime, loading saved launch settings, global plugins and skills. Active replies and test-chat work stop and aren't replayed.
- **Restart Twin** restarts this bot's Twin process, and the Console reconnects. Saved settings and history remain, but unsaved edits can be lost, active work stops and queued messages aren't replayed.

To restart one conversation's worker, see [Commands and controls](./commands-and-controls.md).

## Monitor bots on this machine

In **Console > Settings > This machine**, **Bots on this machine** shows each host bot's status, active thread count, running or queued threads, a brief current-turn preview, and links to Console (`127.0.0.1`) or the latest Teams message. `twin-daemon` also reports host CPU, memory, and disk metrics and shares compact snapshots over the Relay `botState` stream (`/portal/api/events`).

## Stay online

Twin replies only while its computer is on and running Twin.

- Console > Settings > Connection & identity > Connection and sign-in shows relay, sign-in, quota and readiness.
- Use `/login` in Owner 1:1 (or `node dist/index.js login` in `twin-main/`) for GitHub Copilot CLI accounts (`github.com` or `*.ghe.com`). Relay sign-in uses native Entra MSAL via Console **Sign in** or `node dist/index.js auth login` (no Azure CLI needed for end users). See [Troubleshooting](./troubleshooting.md).

## Manage your bot's identity and Portal settings

- In **Console > Settings > Connection & identity > Bot identity & Portal**, you can edit this bot's display name and icon directly using **Emoji presets** or **Upload image**.
- Saving updates Console, Azure Bot Service and the Relay immediately; Teams displays the new name or icon after you download and upload the updated Teams app package (`.zip`).
- Microsoft Teams clients cache bot names on message headers and existing 1:1 chats, so the old name can persist for 24+ hours after uploading the updated `.zip`. To refresh sooner, check Teams Web, clear the Teams desktop cache, or remove and re-add the app.
- If your Relay hasn't been updated to support Console editing yet, Console falls back to **Manage this bot in Portal** so you can edit there.
- Capability cards stay in the Portal (**Manage this bot in Portal** / **Edit this bot's capability card**).
- In the Portal, you can enable or disable a bot you own. Disabling stops it receiving messages; it doesn't delete data or remove the bot from Teams.
- The Portal's online, unknown or offline status is separate from the enabled setting, and neither starts Twin on your computer.
- The local Console runs on `127.0.0.1` on the machine running your Client. The Portal cannot open it remotely or wake the computer.
- After updating a bot's display name, icons or manifest, download and upload the latest Teams app package (`.zip`) in Teams by following [Add to Teams](./add-to-teams.md).

For first-time setup, see [Get started](./get-started.md).

## Retire a bot permanently

To pause messages, use **Disable bot** instead. To retire a bot, select **Review cleanup** on its Portal details page. Verify its name, ID and provisioning mode. **Managed** retirement deletes the Azure Bot and managed identity. **Manual** retirement leaves Azure resources intact. Neither deletes the Teams Developer Portal definition.

1. In Teams, open **Apps → Manage your apps**. Remove the app from your personal apps, then teams and channels, then group and meeting chats. Coordinate with other users, team owners or organizers for installations you can't manage. Removing a team app can affect the whole team.
2. Record each result and select **Review results**. Portal neither verifies nor uninstalls apps. Use **Retry or edit checks** for failed or unverified items. Only the owner may accept the risk of manual follow-up. Admins must resolve every item.
3. Type the exact bot name and choose **Permanently deprovision**. This disconnects the bot and **cannot be undone**. Remaining installations may stop responding and be difficult to remove.

Bookmark the summary. Owners and Portal admins can revisit the same URL after removal. Check Portal and Azure status before retrying a failed removal.

If managed retirement stops with Azure error **04606**, send your Relay administrator the bot ID and time of the failure. Wait for them to confirm the identity issue is resolved. Then open **Check retirement status**, review the saved checks and confirm removal again.
