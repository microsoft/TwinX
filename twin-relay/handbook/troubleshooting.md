## No reply

- First replies may take longer while Copilot starts. Check the portal's **online/offline** badge.
- Open the URL printed by `node dist/index.js start` (or `twin start` if installed via `upgrade --from <zip>`); it may use a port other than 7321.
- Try **New test chat**. If it works, check the Teams mention and connection.
- **Teams mobile channel `@bot` reply gets no receipt reaction:** Teams mobile can occasionally show a purple mention chip (especially with a literal `@` inside the chip) while saving empty mention metadata, so Teams never delivers the message to Twin. If no [receipt reaction](./receipt-reactions.md) appears within a few seconds, re-select the bot from Teams' `@` picker and resend.
- Inspect **Transcript / SDK** before starting duplicate work.
- **“The destination session is not available” with a session lock warning:** Close any other Copilot instance using this session normally, then retry. After a Windows crash, a stale marker can also point to a reused process ID. The bot owner can check the Twin logs for `sdk lock` and compare the reported PID with Task Manager. Don't stop an unrelated process or delete live locks. Once that process exits normally and Twin is idle, restart Twin and retry. On Windows, startup automatically removes verified dead, unused marker pairs for saved Twin sessions on local fixed drives; it skips live or uncertain owners.
- **`PEER_INVITATION_UNRESOLVED` / `MENTION_UNRESOLVED`:** Twin blocked a reply because a Peer bot mention could not be qualified in this conversation (or Peer discovery was unavailable while checking an unresolved structured mention). It posts a failure notice in the same conversation and marks the request failed, not answered. Confirm the target Twin is enabled in that conversation (or wait for Peer discovery to recover) and retry, or ask for a reply without that mention. When Peer discovery succeeds, an unresolved non-bot name (such as a display name missing an organization suffix) falls back to plain `@Name` text so the reply still sends.

## Offline or restarting

- After a brief connection loss, reconnect the same Twin installation before resending. Updated clients and Relays automatically retry unconfirmed Teams messages on reconnect for up to 10 minutes. The Relay holds up to 256 activities per bot in memory; a Relay restart, heavy traffic, or switching computers can prevent recovery. Older versions cannot recover messages already sent to a stalled connection.
- **Offline notice grace period and post-delivery update:** When a recently connected bot drops briefly, the Relay waits up to 15 seconds before posting an offline notice so quick automatic reconnects do not show a misleading offline warning (bots offline longer than 15 seconds, or not yet connected since a Relay restart, notify immediately). If an offline notice is posted and the buffered message(s) are later delivered within the 10-minute retry window, the Relay updates that notice in-place to confirm reconnection and delivery; expired or undelivered messages keep the original offline notice unchanged. Updated clients also proactively refresh expired or near-expiry Relay tokens on disconnect to avoid an extra sign-in retry round-trip. Relay and client updates are independently backward-compatible and can be deployed in either order.
- On the **portal → your bot**, **Online/offline notifications** are enabled by default for new bots to send status changes to your personal chat (toggle per bot). New Relay instances enable this feature by default; a service administrator can disable it globally in Admin Settings.
- Windows monthly updates may restart the computer and take Twin offline. Start Twin again after the update.
- **Settings → Keep this machine awake** helps prevent sleep, but cannot wake an offline computer or prevent an OS restart.

## Install or sign in

- **Node/native-module error:** **Node.js 24+** is required (matching `.node-version`). Current Twin versions detect a native SQLite ABI mismatch at startup and attempt one repair without changing your bot data. Older versions can be repaired without reinstalling: stop instances using the affected version, run `npm --prefix "<installation directory from the error>" rebuild better-sqlite3`, then start Twin again. Keep npm's error output if repair fails; check network access, file locks and any required C++ build tools. Do not downgrade a company-managed Node installation.
- **Interrupted SQLite repair:** a `.twin-sqlite-repair.lock` in the affected installation prevents concurrent repairs. Wait for an active repair to finish. If it was interrupted, confirm its npm/compiler processes have exited before removing that exact lock file and retrying.
- **`twin` not recognized:** source checkouts run via `node dist/index.js <command>` from `twin-main/` and do not install a global `twin` command. The `~/.twin/bin/twin` launcher is created only when using `upgrade --from <zip>` — add `~/.twin/bin` to your `PATH` and open a new terminal (or `source ~/.bashrc` / `source ~/.zshrc` on Linux/macOS).
- **Linux Node.js version `< 24`:** Ubuntu/Debian's default `apt install nodejs` installs Node 22 or older. Install Node 24+ via NodeSource (`setup_24.x`), `nvm`, `fnm`, or `nodejs.org`, then rerun `npm run setup`.
- **SHA256 mismatch:** retry; never skip validation.
- **Azure / Relay sign-in (`INVALID_TOKEN`):** click **Sign in** in the local Console or run `node dist/index.js auth login` from `twin-main/` to complete native Microsoft Entra MSAL sign-in (no Azure CLI is required for end users). This authenticates Azure Relay only, not GitHub Copilot.
- **GitHub credential authority error: Sign in to Microsoft Entra again:** As the bot owner, wait until the bot is idle, then select **Restart Copilot** in the Twin Console. This interrupts active work across the bot's chats. Check what completed before retrying; Twin doesn't replay interrupted work automatically. If the error persists, send `/login` in your Owner 1:1 chat or run `node dist/index.js login --web-flow` from the `twin-main` directory.
- **Copilot HTTP 401 (`unauthorized: token authentication failed`) or `Unable to discover model capabilities`:** for `Unable to discover model capabilities`, check available models with `/model` first. Otherwise, as the bot owner, wait until the bot is idle, then select **Restart Copilot** in the Twin Console. This interrupts active work across the bot's chats; check what completed before retrying a failed task because Twin doesn't replay it automatically. If the error persists, follow the Copilot sign-in steps below.
- **GitHub / Copilot CLI sign-in:** send `/login` in your Owner 1:1 chat (to sign in with a device code or switch accounts) or run `node dist/index.js login` from `twin-main/` on your computer. If a previously signed-in bot loses Copilot CLI sign-in, Twin sends a one-time alert to your Owner 1:1 chat and replies with a neutral unavailable notice (without Owner sign-in instructions) in other conversations until Copilot is signed in again.
- **`NOT_OWNER`:** use the registered owner's account.
- **`BOT_DISABLED`:** ask an admin to re-enable the bot.
- **`SANDBOX_UNAVAILABLE` or session startup blocked:** Twin enables Copilot OS command sandboxing by default (MXC on Windows, Seatbelt on macOS, `bwrap` on Linux) and blocks sessions if your host reports `supported: false`. Check the local client logs for the host diagnostic and see [Security & privacy](./security-and-privacy.md#command-and-mcp-sandboxing-copilot-sandbox--mxc) for sandbox prerequisites and `local-overrides.json` options.
- **Adding a new bot:** click **Onboard a new bot** in **Console → Settings** (or run `node dist/index.js start --onboard` from `twin-main/`), then import its zip.

## Working with another Twin

- **`Channel tracked Tasks are not supported`:** in a channel, @mention the other Twin instead.

## Update on your computer

See [Updates and maintenance](./updates-and-maintenance.md#upgrade-twinx) for upgrading from Git source or an offline `.zip` package.

## Get help

- **Ask your Twin to analyze the error first**, if it is reachable.
- Otherwise, share the time, OS and a cropped Status/error screenshot in **community**.
- Logs: `<data-root>/<botAppId>/logs/` (defaults to `./data/` when running from source, or `~/.twin/data/` when installed via `upgrade --from <zip>`). Share only relevant redacted lines, never tokens or full private logs.

### Sensitive values in diagnostics

Twin filters recognized credential fields and common token forms from its
structured logs, console echo and SDK/sub-agent diagnostic copies. The same
filter applies when the Console replays or downloads older diagnostic records;
the original older files are not rewritten. SDK diagnostic streams and cached
snapshots use the filtered copy as well. This protection is automatic after
upgrading and restarting Twin; there is no setting to enable.

The Console transcript's expandable tool details and runtime error notices
are filtered when read from the native journal too. User, assistant and
reasoning text in that transcript remains unchanged; filtering tool details
does not edit the tool's actual input, result or native journal.

Filtering is best-effort, not a guarantee that a file is safe to share. It does
not block sensitive input, detect arbitrary secrets, change conversation
messages or tool execution, or rewrite Copilot's own session journals. Review
diagnostic exports before sharing them. Invalid JSONL records are withheld from
diagnostic downloads rather than exported without structured filtering.
