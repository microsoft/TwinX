- Download your bot's zip from its portal page.
- In Teams: **Apps (+) → Manage your apps (gear icon) → Upload an app → Upload a custom app**.
- Pick the zip, click **Add**, then click **Open** for a 1:1 chat or pick a channel, chat, or meeting and click **Go**.
- For a channel, use a **Standard channel** or a **Shared channel** (when the manifest declares `supportsChannelFeatures: "tier1"`). You can also use **Manage team → Apps → Upload an app**.
- You must repeat the steps above for each new group chat or new channel where you want the bot.
- Select the bot from Teams' `@mention` picker and send a short request.

## Ask Twin to install or update its Teams app

As the bot owner, you can also ask your Twin directly to download its latest official Teams app ZIP from its paired Relay and install or update it in:

- Your **personal 1:1 chat**, or
- A named **Standard** or **Shared** Teams channel.

How it works:

- **On-demand and owner-only:** Runs only when the verified human owner explicitly asks; non-owners, peer bots and sandbox test chats are rejected, and it never triggers automatically on startup or update.
- **Verified download:** Uses Twin's active owner sign-in to download the official ZIP from this bot's paired Relay and checks `manifest.json` (matching bot ID, icons, scopes and `supportsChannelFeatures: "tier1"` for shared channels).
- **Non-intrusive upload and manual fallback:** Twin uploads through **Upload a custom app** (never **Submit an app to your org**) via a temporary isolated browser profile (using local Edge/Chrome or an available browser tool) without restarting Teams desktop or altering your primary browser profile, then cleans up the temporary browser processes, profile and local ZIP. If Teams Web sign-in/MFA or UI changes prevent automated upload, Twin leaves your sessions untouched and returns the verified local ZIP path with manual upload steps.
- **Staged reporting:** Twin reports download/manifest checks, Teams Web upload and destination verification separately (for shared channels, checking **Manage channel → Apps** for `Added to Channel: Yes`). Message replies are not tested automatically unless you ask.

