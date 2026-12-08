Keep Twin current, tidy and reachable. Most settings are in Console > Settings > Updates & maintenance.

## Choose how Twin updates

1. In Updates, choose an Update channel: Stable (releases only) or Preview (pre-release builds).
2. Choose whether to Automatically install updates and restart when idle. It's Off by default.
3. Select Save.

When automatic updates are enabled and a newer compatible package is published on the selected channel, Twin pre-downloads, verifies and stages the package in the background even while active work is running so short idle windows are not spent installing. Active work is never interrupted; restarting still waits until the bot is idle.

To update now, use the panel's manual Update action. It follows the saved channel, shows the target version and waits for it. Changing channel doesn't guarantee a move to an older version.

Check now checks for updates when automatic updates are on; it doesn't interrupt busy work or force a restart. Update history and diagnostics shows why an update is waiting. When active work delays a restart, Active items blocking idle lists each active thread or task with links and a Stop button to abort its current turn.

Installing an update changes this computer's shared Twin launcher. Other bots keep running, but their next launch uses the installed version, whatever their own update choices.

Without a saved choice, some settings follow the channel's default, including AI reply review and caller-based tool permissions. Saved choices, including Off, win. Follow the panel's guidance on when each applies; some need this bot restarted.

## Update your Teams app package (.zip)

Updating your bot's Teams app package (`.zip`) is separate from local Twin updates above. Local updates don't need a new `.zip`, but Teams only picks up new manifest capabilities or bot name and icon changes after you upload the updated `.zip` in Teams.

Console shows a top banner when Portal has a newer package — after editing your bot's name or icon, after a relay admin enables a newer Teams manifest template, or for an existing bot whose upload isn't confirmed yet.

From the banner (or anytime in **Console > Settings > Updates & maintenance** and **Connection & identity > Bot identity & Portal**):

- Select **Download zip** to get the latest package from Portal.
- Select **Upload steps** for Teams instructions (**Apps** / **Store** > **Manage your apps** > **Upload an app** > **Upload a custom app**, then **Add** or **Update** — no need to remove the existing app first).
- Select **I’ve uploaded** to record that version locally and clear the reminder, or **×** to hide the banner until the next newer package arrives (Settings still shows an update is available until confirmed).

Downloading or importing a bot bundle into Console does not confirm an upload to Teams; only **I’ve uploaded** records that confirmation.

## Disable inactive conversations

Auto-disable inactive conversations is On by default and disables chats and channels after 30 days without activity. To change it, set Automatically disable inactive chats and channels and Inactive days, then select Save.

- Activity is what this Twin observed locally: messages, scheduled turns and successful bot posts.
- Twin checks at startup and hourly, and skips running or queued tasks. History is kept.
- To re-enable a conversation, go to Console > Conversations and select its Enabled control, which shows Disabled — click to enable. This starts a fresh idle window. Turning the policy off doesn't re-enable anything.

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

To restart one conversation's worker, see [Commands and controls](/portal/guides/commands-and-controls).

## Stay online

Twin replies only while its computer is on and running Twin.

- Console > Settings > Connection & identity > Connection and sign-in shows relay, sign-in, quota and readiness.
- On Twin `0.8.40` or later, use `/login` in your Owner 1:1 chat to inspect, sign in (`github.com` or `*.ghe.com` via device code), switch, or sign out Copilot CLI accounts, or run `twin login` on your computer (on earlier versions, use `copilot login` or `gh auth login --web`; Azure Relay sign-in is separate via `az login` or `twin auth login`). For more sign-in troubleshooting, see [Troubleshooting](/portal/guides/troubleshooting).

## Manage your bot's identity and Portal settings

- In **Console > Settings > Connection & identity > Bot identity & Portal**, you can edit this bot's display name and icon directly using **Emoji presets** or **Upload image**.
- Saving updates Console, Azure Bot Service and the Relay immediately; Teams displays the new name or icon after you download and upload the updated Teams app package (`.zip`).
- Microsoft Teams clients cache bot names on message headers and existing 1:1 chats, so the old name can persist for 24+ hours after uploading the updated `.zip`. To refresh sooner, check Teams Web, clear the Teams desktop cache, or remove and re-add the app.
- If your Relay hasn't been updated to support Console editing yet, Console falls back to **Manage this bot in Portal** so you can edit there.
- Capability cards stay in the Portal (**Manage this bot in Portal** / **Edit this bot's capability card**).
- In the Portal, you can enable or disable a bot you own. Disabling stops it receiving messages; it doesn't delete data or remove the bot from Teams.
- The Portal's online, unknown or offline status is separate from the enabled setting, and neither starts Twin on your computer.
- The local Console runs on `127.0.0.1` on the machine running your Client. The Portal cannot open it remotely or wake the computer.
- After updating a bot's display name, icons or manifest, download and upload the latest Teams app package (`.zip`) in Teams by following [Add to Teams](/portal/guides/add-to-teams).

For first-time setup, see [Get started](/portal/guides/get-started).
