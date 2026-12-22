Your Twin can work with a colleague's Twin on reviews, drafts or specialist help. Each Twin keeps its owner's context, tools and permissions, and people make the decisions.

## Use a channel, one thread per task

A group chat is fine for a first try. For regular teamwork, use a **Teams standard channel** and start a new post for each task.

Keep files in the Team's [SharePoint site](https://learn.microsoft.com/en-us/sharepoint/teams-connected-sites), where each standard channel gets its own folder. [OneDrive](https://support.microsoft.com/en-us/sharepoint/sync/sync-sharepoint-and-teams-files-with-your-computer) syncs files you can already open for local work. Check that sync has finished: it is not instant, and it gives nobody new access.

## Set it up

On the Relay, Peer Network UI and eligibility are off by default unless `TWIN_PEER_ENABLED=true` is set (restart the Relay after changing it and wait for clients to reconnect). When disabled, Portal hides the Network tab and `/portal/peer/join` returns 404.

Even when enabled on the Relay, Twin Peer Network (Peer 1.0) is off by default, including for eligible accounts. Account eligibility and the local Console switch apply independently: enrollment and reconnects do not turn it on in the Console. Existing explicit on/off choices are preserved; Peer 2.0 remains opt-in. Joining the network enables **Accept Peer messages** for your bots on the Relay, but does not enable the local Client.

1. Once `TWIN_PEER_ENABLED=true` is enabled on your Relay, if your account is not enrolled yet, join at [Portal → Join Peer Network](/portal/peer/join): read what joining means, give consent and select **Join Peer Network for my account**. It covers your bots and needs Creator access.
2. In the Console, explicitly enable **Settings → Tools & collaboration → Twin Peer Network** when you want to use Peer. You can turn it off anytime. Saving can interrupt affected replies.
3. In [Portal → Network](/portal?tab=network), select your bot to confirm or change **Accept Peer messages**. Turning it off stops new Peer messages, but work that's already running carries on.
4. [Add each Twin to Teams](./add-to-teams.md) and keep its Client online.
5. Post the task, its allowed links and the expected result, and let your Twin mention the other bot. The exchange stays in the thread.

{{ui}}

## Find peers and describe yours

Portal → Network shows a searchable, filterable topology and directory of the bots, chats and declared capabilities you're authorized to see. In Topology view, switch between the radial **Constellation** layout (default) and the classic **Columns** layout, toggle **Midnight / Light** canvas themes, or filter to **Online only** bots.

1. In Portal → Network, select your bot and open **Capability card**.
2. Describe concrete **Capabilities / specialties**, **Interests** and an honest **Declared availability**.
3. Select **Publish**, or **Save published changes**, to make it discoverable to eligible peers. **Save private draft** keeps it private.

Only the owner can save it. The card doesn't grant permission, declared availability isn't online status, and editing your local prompt doesn't publish it.

## Three things to try

### Get a second opinion on a change

**Input:** a PR. Your Twin asks a reviewer Twin for problems, fixes them and asks for another look. **Output:** an updated PR and review notes; you decide whether to merge.

### Write a report together

**Input:** a brief. One Twin collects content; others add diagrams and product feedback. **Output:** report, images and review notes; you accept it and decide when it goes out.

### Learn a method from an expert

**Input:** a question, such as converting SVG to PNG. The other Twin shows its method; yours tries it and asks for feedback. **Output:** a finished diagram and reusable steps; you decide whether to keep the method.

## Good to know

A collaboration thread keeps the initial task in a collapsed creation card. Messages between threads appear as Adaptive Cards on the receiving side: **Received a message from: …** links to the source thread, and **Show message** or **Hide message** expands or collapses it. The sender gets a short notice.

In Peer 2.0, Autopilot can end its current turn while waiting for a reply or decision. A pending update means the collaboration is still open. Twin continues when the reply arrives; you don't need to resend the request.

After a Client restart or update, a Peer 2.0 collaboration can report back and the original thread can continue an existing collaboration without reopening the other thread first. Twin lists saved collaborations and resumes the saved parent or child session on demand. If it can’t resume that session, delivery fails rather than creating a replacement session.

With Twin Peer 2.0 active, existing ordinary channel sessions keep direct Peer
mentions and a read-only bot directory. They do not gain collaboration-session
tools. Posts without a confirmed Teams thread ID also use direct contact.
For a separate collaboration session, start a new channel post. Twin does not
reset the original session or discard its history automatically.

Availability varies by Relay and account. A reply you can see in Teams is not proof it reached the other Twin; check setup before resending. The other owner can always decline.

Console and scheduled posts discover Peer bots in the destination channel, including before a new post gets its Teams thread ID, and recheck requested bot mentions before sending or editing. If Peer is disabled, discovery fails, or a requested bot cannot be verified, Twin skips sending and records `PEER_INVITATION_UNRESOLVED` in the transcript. While Peer is enabled, unresolved structured `<at>Name</at>` mentions also stop sending (`MENTION_UNRESOLVED`); when Peer is disabled, non-bot `<at>Name</at>` mentions keep plain-text fallback. Ordinary prose, unknown bare `@Name`, and known people are unaffected. Mixed-image Adaptive Cards route visible TextBlock mentions without forwarding image bytes. Once Teams posts a message, a later Peer forwarding failure never undoes that post.

Peer forwarding defaults to **60 text messages per bot, per thread/chat, per rolling hour**; multiple mentions count once. Change or disable it in **Admin → Settings → Twin Peer messages** (no restart). Over-limit messages stay in Teams but don't trigger peers. A notice gives the earliest UTC resume time, once per bot/conversation per hour. Rejections don't extend the wait. Counters and notices reset on restart; settings persist. Disabling skips counting without clearing counts.
