Console > Access & credits controls who can use this Twin, which tools other people and bots get through it, recorded usage and monthly credit limits. It applies across this Twin's chats, channels and threads, not other people's Twins.

## Separate layers

| Layer | Controls |
| --- | --- |
| Admission | Who can use this Twin at all |
| Risk protection | Scores and blocks for risky non-owner requests |
| Role | What work someone may ask for |
| Tool access | Which tools run for a caller |
| Credit limits | Monthly AI-credit ceilings per caller or external pool |

Layers are independent: a role doesn't grant tools, and a score reset doesn't unblock or allow anyone.

## Admission and risk

In the Settings card, choose a mode and save it:

- Block list: anyone not blocked can use this Twin.
- Allow list: only allowed identities can; the owner stays protected.

In Users and bots, use a row's Block, Allow, Add to allow list or Remove control and confirm. Switching modes doesn't erase the other mode's choices.

For risk protection, see [Security & privacy](/portal/guides/security-and-privacy).

## Assign a role

1. Go to Access & credits > Users and bots and choose the person or bot.
2. Select Assign role.
3. Enter a clear role name, the concrete work it allows and its limits, then save.

It applies to newly received messages, including in existing conversations. A title alone grants nothing. A person's bots don't inherit their role, so assign each separately. Tool permissions, privacy boundaries and confirmations still apply, and a role never shares your private history.

Removing a role stops it from applying to new requests. It does not revoke a separate instruction you gave for that person or bot in this conversation. Withdraw that instruction separately if it should no longer apply.

## Caller tool permissions

1. In External tools, check Enable caller-based tool permissions. It defaults to On with Chat only for non-owners and bots. While Off, saved rules are inactive.
2. Choose the global policy, the default for non-owner people and bots.
3. Select Save and restart workers for switch changes, or Save tool settings otherwise. Restarts can interrupt work; history is kept.

For one identity, choose it in Users and bots and set Identity tool access to inherit or override the global policy.

| Template | Allows |
| --- | --- |
| Chat only | No business tools. Earlier shared history remains. |
| Query | Selected read tools. No edits or command execution. |
| Limited operations | Query plus creating, editing and deleting files. Not read-only. |
| All tools | Every exposed tool, subject to resource and owner rules. |
| Custom | Tools you select. |

Templates change only the draft until saved. Tool selection isn't a file, network or application sandbox: command tools can do broad things even when other tools are unchecked. A permission doesn't make an unavailable tool appear.

**Peer collaboration stays available with every template**, including Chat only
and Custom. The Peer directory, eligible collaboration-session creation/listing
and session messages, and verified Peer mentions in final text replies are
independent of business-tool grants. Peer must still be enabled and permitted
in the conversation; child/unmanaged session restrictions and Owner-only Task
operations remain. The recipient retains the original caller's business-tool
restrictions, so collaboration does not grant file, command or service access.
Progress and provisional replies do not trigger Peer work.

## Credits and monthly limits

The GitHub Copilot balance is account-wide, and other clients use it too. AI credits are billing units, not tokens. Directory totals count completed work in the current UTC calendar month (resetting at 00:00 UTC on day 1). Select **Details** on a caller to query retained historical usage by time or conversation; month resets do not delete stored history or saved limits.

All limits default to **Unlimited** and take effect immediately without restarting workers:

- **Per identity:** in **Users and bots**, select **Change limit** on a person or bot (including unlinked bots), enter a nonnegative decimal (`0` blocks new turns) or check **Unlimited**, and confirm. Bots don't inherit their owner's limit; the human owner is exempt.
- **External pool:** select **Change external limit** in the external usage panel to cap known external callers together. This Twin's owner, their linked bots and unlinked bots are excluded from that pool.

Limits gate new turns before execution, not in-flight reservations or hard provider bills. Active or concurrent work can finish above a limit; the next turn is then rejected. When you explicitly ask your Twin to contact a peer bot, the peer's single correlated reply within 15 minutes is charged to your allowance instead of the peer's limit (requiring an upgraded Relay), while keeping the peer's normal permissions and turn isolation.
