Working hours control when Twin answers incoming requests while keeping named people and their bots reachable 24/7.

## Set it up

Go to Console > Settings > Messages & replies > Working hours.

1. Use the top action bar to turn on **Enable working hours** (off by default). The bar stays pinned at the top of the card and shows the live status (`Off`, `Open now`, `Closed now`, or `Invalid (closed)`), unsaved-change count, **Reset**, and the primary **Save** button (`Ctrl+S`).
2. Configure **Schedule & time zone**:
   - Search and select an IANA time zone by city, region, alias, or UTC offset (for example, `Asia/Shanghai` or `+08:00`), or select **Use local** to fill your device's local IANA time zone.
   - Set the daily **Working window** (`Start` to `End`) and toggle **Working days** using the day pills or the **Weekdays** / **Every day** quick presets.
   - Check the live preview bar for the current time in the selected zone and whether the window is open or closed.
3. Configure **Always-on exceptions (24/7)**:
   - Selected people and bots appear at the top as removable chips (with `×` to remove an entry and **Clear all** to clear the draft), along with a summary of known bots automatically covered via their selected owner.
   - **People** tab: search this bot's locally observed human users by name or identity ID, optionally filter to **Selected only**, and check multiple people. Duplicate names show a **Same name** tag, and multi-tenant lists include each user's tenant prefix alongside their AAD identity. Their bots also qualify via trusted Peer owner ID.
   - **Bots** tab: search known bots observed by this Twin by name, owner, or App ID, optionally filter to **Selected only**, and check bots directly. Bots whose verified owner is already selected under **People** show a **Covered via owner** badge.
   - Expand **Advanced manual entry** under either tab to view or edit raw entries (`tenantId:aadId [optional label]` for people; `botAppGuid [optional label]` for bots).
4. Select **Save** in the top action bar.

Only the bot owner can change this setting. Invalid enabled settings fail closed instead of answering 24/7 — while the saved configuration is invalid, the status pill and preview report `Invalid (closed)` / failing closed until you save a valid configuration.

Selections remain visible as chips while you search or switch tabs.
Searching, toggling, removing chips, clicking **Reset**, or opening/closing **Advanced manual entry** only updates the local draft.
Only **Save** persists changes and applies the setting, without a restart.

The **People** and **Bots** pickers use the bot's locally observed Teams users, bots, and roster tenant bindings,
not the full tenant directory; email and UPN search are not available.
People without a resolved tenant cannot be selected automatically. Use
**Advanced manual entry** with verified `tenantId:aadId [optional label]` values instead.
Previously saved identities remain selected even if absent from the current list.
Loading or saving failures preserve the draft; use **Retry loading people** or **Retry loading bots** for a
failed lookup. Native switches, checkboxes, search inputs, combobox controls, and removal buttons support keyboard use.
Always-on selections do not bypass permissions or blocklists.

## Outside working hours

- Owner messages and allowlisted people or bots run immediately.
- Other requests are held silently in a local queue — no model run, reply, or receipt reaction.
- Replies, edits, public progress cards, and Peer Task results crossing window close wait for the next window.
- When the window opens, queued messages per conversation run together in order with a first-line arrival and wait notice (20/sender, 500/bot, 7-day expiry). Crash-interrupted items are flagged for owner review instead of retried; dismiss them from the bottom queue strip.

See [Security & privacy](/portal/guides/security-and-privacy) for access rules and blocklists.
