# twin-relay

Shared Twin bot service: one Azure App Service hosting a **multi-bot
relay** + **management portal** for an entire team.

Each teammate has their own Azure Bot identity (so Teams routes
correctly and manifests are unique), but the App Service, App Service
Plan, AAD app reg, and Web App are all shared.

## Shared local/cloud composition

The production entrypoint and local tests reuse `registry/runtime.ts` for
repositories, `http.ts` for compression and request/header handling, `peer/runtime.ts`
for Peer qualification and delivery, and `portal/peer-bindings.ts` for Portal
reads and mutations. Local execution does not maintain a separate Network page
or bypass the native Peer scope checks.

Portal authentication and Azure resource dependencies can be supplied
by an embedding host; production defaults remain `buildAuth` and `AzureOps`.
The local login provider retains the native session contract and sign-in hooks.

## Client update source

Every relay serves its own local client distribution (overlay-first files and
package assets) by default, so deployments never inherit or redirect to another
organization's relay unintentionally. When serving `/install.ps1` and
`/install.sh`, the relay injects its configured `TWIN_PUBLIC_BASE_URL` into the
script so users running the one-liner download metadata and bundles from the
same deployment.

Set `TWIN_AGENT_DISTRIBUTION_URL` to another HTTPS origin when a relay (such as
a shared test instance) should delegate client distribution via temporary HTTP
307 redirects for the version catalog, installers, metadata, and bundles.
The value `local` (or unset) selects local mode, which uses overlay-first files
and permits normal hotpush Stage and Promote operations.
An invalid origin or the relay's own origin stops startup.
A configuration change requires a relay restart.

The shared source must publish public distribution files without authentication.
Redirects do not copy request queries, credentials or private bot data.
Source errors do not fall back to stale local files.
Stable and Preview retain their selection rules and SHA256 checks.
This change does not enable automatic installation or change bot connections.

```mermaid
flowchart LR
    C[Client] --> T[TEST1 or TEST2]
    T -->|HTTP 307: public distribution only| S[Shared release source]
    S --> M[Stable and Preview metadata]
    S --> B[Installers and matching bundles]
    T -.->|TWIN_AGENT_DISTRIBUTION_URL=local| L[Local overlay and package files]
```

```mermaid
sequenceDiagram
    participant C as Client
    participant T as TEST1 or TEST2
    participant S as Shared release source
    C->>T: GET /api/agent/versions
    T-->>C: 307 to the shared catalog, no-store
    C->>S: GET /api/agent/versions
    S-->>C: Stable and Preview version, SHA256 and size
    C->>T: GET /agent/twin-main-VERSION.zip
    T-->>C: 307 to the same source, no-store
    C->>S: GET the selected bundle
    S-->>C: Bundle bytes
    C->>C: Verify size and SHA256 before installation
```

The Mermaid blocks are the editable sources for the overview and request flow.
The relay does not proxy, store or republish the shared source's files.

## Teams installation manifest

The default template uses the stable Teams manifest schema **1.30** and app
version **1.2.11**. It omits deprecated `packageName` and preview-only
`bots[].supportsSessions`, while retaining the 12 shared slash commands, three
personal prompt commands, targeted messages, channel features, and owner console
tab. Each shared command is also a `prompt` entry whose text is `/<command>`:
choosing it from the channel/group @mention quick prompts inserts
`@bot /<command>`, which the relay admits as an addressed owner-only command
instead of the bare word taking the chat path. Schema 1.19 is not a drop-in replacement: it lacks these newer command
fields and only permits ten commands per list.

Personal prompts place `/diagnose` next to `/help`, replacing `/todos` while
retaining `/usage`. The shared 12-item slash list replaces `/status` with
`diagnose`, and now replaces the `restart-copilot` shortcut with `btw`.
Removed shortcuts remain supported Main commands through `/help` and Console.
Like `fork`, `btw` is a native targeted slash-menu entry; the submitted question
and answer stay private to the owner. Ordinary `@bot /btw` messages do not
enter this command path. `/ask` remains an alias,
not a second menu slot. Enable a Main version supporting the selected commands
before updating the app package; older Main versions reject them as unsupported.

ZIPs still include the bot's icons, `twin-config.json`, and `README.txt` for the
existing combined Teams installation/local onboarding flow. App and bot identities
are unchanged.

Updating this code default does **not** replace an existing saved template.
Downloads use the selected relay's active revision. In **Admin > Manifest
templates**, edit that revision, save a new app version, then explicitly enable
it. Saving alone does not change downloads, and enabling does not update already
installed Teams apps. Existing administrator-selected preview templates remain
readable and are not automatically migrated.

## Peer Network client eligibility

The admin Creator and Network eligibility allowlists have independent forms
and Save buttons. Saving one leaves the other unchanged; only Network saves
trigger Peer reception synchronization. The existing POST also accepts both
fields for older clients, but missing fields never clear a list.

Signed-in users can visit the direct URL `/portal/peer/join` to read
the account-wide effects and explicitly enroll
themselves. The guide is readable by any signed-in user, but joining requires
the Portal's existing Creator eligibility check (including its existing admin
behavior), rechecked on every POST. Viewers see an explanation instead of the
join form. GET auto-routing is unchanged; no extra POST routing check is added.
The POST requires same-origin consent and derives the UPN (login email)
only from the authenticated session. It appends that UPN to this Relay's
`network_users`, preserving other entries, then invokes the existing one-time
bot reception sync. Concurrent enrollment writes are serialized within the
Relay process; storage errors do not overwrite eligibility with an empty list.
Enrollment does not grant Creator or admin access. The page explains shared
conversation discovery, relayed messages/tasks, AI-credit usage, and both
per-bot reception and client-side off switches. Existing members see their
joined state rather than another automatic opt-in. The page is not linked from
Portal navigation. Its concise user-facing copy avoids infrastructure and
environment terminology, and links directly to Network for per-bot controls.
The shared Portal header's Home link points to `/` (the homepage), including
Network and handbook pages; it is never relabeled as My bots.
The joining guide distinguishes stopping reception in Network from stopping
outgoing Peer messages in Console Settings. Its active Peer Network tab retains
the standard Portal tab styling.

Network shows each bot's connection status in Topology nodes, Directory card
headers, and selection details. Green **Online**, gray **Offline**, and amber
**Status unknown** badges include text, not just color. These use the authorized
connection data for both owned and peer bots; missing presence stays unknown.
Connection status is separate from the capability card's declared availability.

Topology places owned bots in a bounded grid, exact chats in a separate center
column, and peers in a spaced grid ordered by shared chat. Compact SVG nodes
contain their name and connection badge; long names truncate with a full-name
tooltip. Selection highlights connected edges. Fit uses the actual node/group
bounds, and owner dragging still moves its bots together. Directory is hidden
while Topology is selected. Unknown means no trustworthy connection snapshot
was returned, not an offline result. When exact-scope results are merged, a
missing snapshot does not overwrite a known snapshot obtained in the same
request; this does not cache presence between page visits.
Home-Relay batch denials log `peer.directory.batch.bot-missing` after caller
authorization, identifying the validated missing bot ID, exact scope, and
batch size without exposing credentials or changing the existing rejection.
Confirmed cached `deprovisioned` records instead return an internal batch
marker `{ botId, online: null, status: "deprovisioned" }`, with a diagnostic
`peer.directory.batch.deprovisioned` event. Other registered bots return their
normal snapshots. Unknown/unregistered IDs still deny the batch, and single-bot
reads still deny retired bots. No durable history, authorization, or extra
database reads are changed.

Selecting a Topology chat emphasizes its member bots; selecting a bot emphasizes
that bot and its directly linked chats. Owner selection emphasizes owned bots
and their chats. Unrelated nodes and edges fade but remain clickable and
keyboard-accessible. Select the same node again, click blank graph space, close
details, or press Escape in the graph to clear focus. Panning and dragging do
not clear selection, and filtering out the selected node does not fade all
remaining nodes. This interaction is client-only and does not change Directory.

Network page diagnostics retain one `portal.network.request.completed` INFO
summary with phase timings, alongside the existing rendered-network counts.
`portal.network.request.started` and `portal.network.phase.completed` are DEBUG
details, enabled only by the existing `TWIN_LOG_DEBUG=1` setting.
The server-generated `x-twin-network-request-id` response header correlates
authentication, routing, local setup, card/reception/membership reads, stale
verification, directory reads, HTML rendering, and response completion.
Logs include elapsed milliseconds, counts, HTTP status, and partial/aborted
request progress, not search text, cards, cookies, or tokens. They do not measure
browser rendering or add Peer calls, caching, or polling. The existing boot
deployment marker identifies the running build. Keep these diagnostics until
the owner authorizes their removal.

`portal.network.operation.completed` adds request/phase-correlated Table SDK
HTTP operations, Peer HTTP transport attempts, and Peer credential acquisition.
Successful operations and expected 404 lookups are DEBUG-only; failures,
including HTTP 401/403/429/5xx, remain WARN diagnostics. Operation UUIDs and
log-event objects are constructed only when those details will be emitted.
It records table names, templated endpoint paths, methods, status codes, and
elapsed time, never row keys, filters, query strings, request/response bodies,
or credentials. Table timings include SDK retries/authentication; Peer HTTP
timings end at response headers and token timing is logged separately.
These are Relay-side observations, not measurements of the Peer service's
internal database execution. Unrelated requests are not instrumented.

Network GET requests reuse one successful Peer management routing read per
store and one metadata registration per bot/target with unchanged metadata.
Concurrent callers await the same operation. Changed metadata is synchronized
in order, and failed operations are evicted so later reads can retry normally.
This state ends with the HTTP request; the next request reads fresh routing
and synchronizes again. Other routes and inbound caller checks are unchanged.
Reception still rechecks the durable Network eligibility for each bot; cards,
memberships, directories, and online results are not cached. No schema,
configuration, Peer API, or deployment-order changes are required.

On each relay connection, the client asynchronously requests
`getPeerNetworkEligibility` over its authenticated bot socket. Only owners in
`networkUsers` can see or change the local Peer Network setting; admin status
does not grant eligibility. The first eligible lookup enables Peer Network if
no preference is saved. An explicit OFF remains OFF across reconnects and
restarts. A failed lookup is treated as ineligible without delaying ordinary
Teams processing or changing the saved preference.

## Bot icons during registration

Registration offers curated preset icons and local custom PNG/JPEG/WebP image
uploads. Registration allows up to 100 bots per user on TEST portals
(`TWIN_ENVIRONMENT=test`), including normal browser submissions by creators.
Production and unconfigured environments retain the 10-bot limit.

Outline is optional and can be uploaded manually with transparency validation.
When omitted, uploaded registrations leave the outline unset; ZIP downloads use
the bundled default derived from the portal favicon (`public/favicon.svg`).
`scripts/make-default-icons.mjs` removes the gradient tile and reuses
`outlineFromColor` to produce the white mark with transparent padding at 32x32.
Build, bundle and dev regenerate it. Presets retain their supplied outlines,
and existing stored outlines are not overwritten.

Automatic bot registration sends the resolved Teams color PNG (preset, upload,
or bundled default) to Azure Bot Service as an inline `iconUrl`.
Bot Service hosts it on its own icon CDN; the authenticated portal thumbnail
does not need to become public. An icon provisioning error fails creation
rather than reporting success with a different icon. Manual registration still
does not modify caller-managed Azure resources.

## Product page

`GET /` serves the Twin Bot introduction and handbook TOC, built from
`public/index.html` and `handbook/` into the active content pack, behind the
existing Portal tenant sign-in. Product HTML uses `Cache-Control: private, no-store`.

The permanent [feature guide](handbook/feature-guide.md) is a Handbook chapter.
Add chapters through `handbook/contents.json` and rebuild with `npm run handbook`.

The `get_twin_handbook` tool reads `GET /portal/guides?format=json` for the
chapter index and `GET /portal/guides/:slug?format=json` for a complete chapter,
retaining the Handbook's Portal sign-in boundary. They expose only chapter
title/summary or sanitized chapter HTML, canonical source URLs and the active
content revision.

The product page replaces the root redirect; the authenticated management portal remains
at `/portal`, with a **home** link back to the product page.
The upper-right **home** and **handbook** links carry small **New** badges for
all signed-in roles, including viewers. Badges are absolute-positioned corner
overlays, not inline labels: link fonts, colors, spacing, click targets and
the original mobile visibility stay unchanged. The badges are launch reminders,
not per-user unread tracking.
Both use the same SVG favicon extracted from the homepage mark. It is sourced
from `public/favicon.svg`, packed with the content and served at `/favicon.svg`.
The top navigation includes **Customize** after the Teams/mobile link.
The header's **Get started** button opens `/portal`; the hero's **Build your Twin**
button goes directly to `/portal/register`. There is no duplicate header portal link
or lower-page "Make room for your best work" setup block; onboarding lives in the handbook.
The self-contained page includes three keyboard-accessible scenario demos:
**Respond with context**, **Collaborate with humans**, and **Orchestrate agents**
(including a prioritized action queue across multiple agent teams)
and links into the existing portal and guides. The browser makes no API calls and
loads no third-party assets. The normal build and deploy bundle both include it.
The Copilot-inspired spectrum theme uses blue, violet, pink, and warm orange,
with distinct scenario accents and Twin's own logo. It leads with "Give your team
another you." and "Backed by an AI army that never sleeps." Supporting copy pairs
your know-how with specialist agents to pursue bigger ambitions in Microsoft
Teams, day and night, with you in command.
The introduction is paired with a handbook table of contents. Gradient headlines
fall back to solid text in forced-color mode. Short entrance animations run only when the
visitor has not requested reduced motion.
During auto-play each Teams conversation appears message by message, with a
visible **Twin is typing** bubble (three animated dots) inside the Teams UI
before each bot reply, followed by a short entrance animation and reading time
based on message length. The typing bubble occupies the pending message's
reserved space, so the layout does not jump. Rotation
waits until the final message has appeared plus a reading pause; longer
conversations naturally run longer. A pause/resume button controls playback.
An offscreen section or a hidden browser tab freezes progress and hides typing;
returning grants a fresh reading interval without skipping messages. Keyboard
focus, manual selection or explicit pause shows the entire conversation.
Mouse hover does not stop the demo: a pointer resting over the conversation
must not suppress the typing animation.
Explicit resume replays the selected conversation from the beginning.
Reduced-motion visitors start paused with every message visible; explicit
playback remains available without entrance animations. Without JavaScript the native scenario
selector still works, and auto-play controls stay hidden. Each panel fits its own
content; inactive scenarios take no layout space. Height changes when switching
scenarios, but pending messages reserve their space within the selected demo so
typing and message arrivals do not shift its layout.
Under "See what another you makes possible.", three independently readable
scenarios follow the same Thursday launch. A London colleague uses Alex's shared
context while Alex is away in Seattle; Twin then gets Sam's design sign-off and
returns a launch brief without Alex relaying messages. Evening delegation starts
code and research work in parallel, with review following the code changes.
The next morning shows a reviewed fix and an EU market brief, a prioritized
decision queue, and follow-up deliverables after Alex's instructions. Production
release and market spend remain on hold. Example timelines are illustrative,
not delivery guarantees, and the overnight scene names the host-online requirement.
Scenario tabs form three columns, stacking on narrow phones.
Teams-native interaction and mobile delegation connect the three scenarios
to a shared command-center story, with an illustrative phone conversation.
The page makes clear that the host machine must stay connected.
Each scenario uses a responsive HTML/CSS reconstruction of the Teams chat UI:
app rail, chat list, conversation header, timestamps, bot badges, and composer.
Agent progress and priority queues appear inside bot messages. The conversations
are fictional examples, not captured live chats; decorative app controls are
noninteractive and excluded from keyboard navigation.
Typography keeps main descriptive copy at 16px, conversation text at 14px,
and metadata/captions at a minimum of 12px, including on mobile. The Teams
navigation and phone illustrations reflow rather than shrinking their text.
Rotation visibility uses an inset viewport, not a percentage of the section,
so taller text layouts still auto-play on small screens.
The hero illustration uses container-responsive grid slots for the mark and
cards over diagonal color bands rather than orbital rings; only the decorative
backdrop is absolutely positioned.
The mobile example uses an iPhone 17 Pro Max-inspired portrait frame with a
Dynamic Island and one continuous Teams conversation. It is up to 360px wide
and grows to fit content on narrow layouts rather than shrinking text or
requiring inner scrolling. The full exchange and agent-progress card remain
visible together. This is an illustrative device/UI recreation, not a live
integration or a captured device screenshot.

## Handbook: publish content without restarting bots

The homepage's **Your Twin. Unmistakably yours.** section sits after the Teams
and mobile section. It previews custom names, personas and five clickable
Fluent profiles, plus a **Your photo** picker. The default is **Alex's Twin**.
Each avatar loads its own name, persona and sample reply; users can then edit
the fields. Uploading a photo or resetting returns to the personal Twin profile.
Photos are validated as PNG,
JPEG or WebP (8 MiB, 16 megapixels max) and remain browser-local object URLs:
no upload, persistence, bot configuration change, or model call. Reset restores
the credited stock-photo example. Invalid or stale uploads never replace the
current selection. Controls are disabled with a clear note without JavaScript.
The responsive graph stacks its cards on narrow screens.

Its HTML/CSS/JavaScript lives in `handbook/customization.*`; its stock portrait
and source/license record are `handbook/sample-avatar.*` and
`handbook/sample-avatar-source.json`. The builder embeds the small avatar
assets in the homepage so it requires no public image endpoint or third-party
image requests. All of this ships through the content-only handbook publisher.

The public homepage contains the handbook table of contents. `/portal/guides`
is the signed-in book introduction, with one sidebar contents list and a
Start here link (no duplicate list in the article). `/portal/guides/:slug` serves
ten short guides, including **How Twin works** and **Security & privacy**.
There is no Everyday use chapter. Collaboration and
Development agents are labelled **Best practice:**.

The handbook is the single home for end-user usage and troubleshooting guidance. The
portal header has no separate troubleshooting entry, and the bots list no
longer repeats the "Two ways to use Twin" section. The retired
`/portal/troubleshooting` page redirects to `/portal/guides/troubleshooting`
under the existing sign-in and instance-routing checks. Bot-detail help links
point straight to handbook troubleshooting or security/privacy. The old HTML
TSG file and renderer are removed; install/start/auth/recovery/update steps
are in the troubleshooting chapter and sharing risks in Security & privacy.
The legacy `hotpush.ps1 tsg` command is an explicit compatibility alias for
publishing the complete handbook. `hotpush.ps1 web` now publishes installers
only; edit and publish the handbook for end-user guidance changes, subject to the
[Handbook audience boundary](../AGENTS.md#feature-guides-are-part-of-feature-development).

Guide layout follows the topic, not a fixed UI-first template. Authors place
the optional UI map with a standalone `{{ui}}` line in a chapter: setup and
context explain the task first, best practices use the full illustrated Teams scenes as their main content,
and troubleshooting goes straight to symptoms. The architecture guide shows
Teams -> Azure Bot Service -> Twin relay/portal -> the host running Copilot,
distinguishing the management UI from message forwarding and remote models.
The guides prioritize screenshots/UI maps and short bullets over repeated
introductions, success criteria and FAQs. The local-runtime, two-way-report,
one-post-per-task and safe-test-chat explanations follow the owner's walkthrough,
checked against the current product code. No transcript or meeting participant
data is published. UI maps are labelled as illustrations; the registration crop
is generated from `renderRegisterForm` with example data. The existing Teams
installation screenshots remain clickable. Best practices extract only the
primary `tg-visual` scene, without duplicated headers, miniature maps, nested
disclosures or repeated Add to Teams instructions. Session configuration uses
the owner-provided screenshot of the current **System Prompt** UI. Its
internal `#/agents/...` URL is unchanged; documentation uses the display label.
Schedules is a short text-only guide covering timers, cron and script gates.
`handbook/ui-guides.mjs` contains the remaining maps;
`pages.ts` and `twin-main/src/web/static/app.js` are the sources for UI labels.
The existing `/portal/guides/devbox-agents` and `/portal/guides/collaboration`
URLs keep their authentication and illustrations. All chapter images are
authenticated too; the raw content pack is never mounted as a public directory.

Authoring sources:

- `handbook/contents.json`: ordered chapter slugs, titles and descriptions.
  This drives the homepage TOC, chapter menu and previous/next navigation.
- `handbook/<slug>.md`: chapter prose. Raw HTML is disabled in Markdown.
- `handbook/handbook.css`: scoped book and homepage-TOC presentation.
- `handbook/layout.mjs`: complete guide/index layout, navigation, headings,
  footer, index title and Home label on guide pages. This runs only at content
  build time; its output travels in the pack, not in the relay code.
- `public/index.html`: product-page template with one `<!--HANDBOOK_TOC-->` marker.
- `src/portal/guidance-pages.ts`: existing rich Teams scenes. The content builder
  renders these at publish time, so illustration edits also need no relay rebuild.
- `public/portal/guidance/*.png`: screenshot assets, included in the pack.
  New prose images can use
  `/portal/handbook-assets/__HANDBOOK_REVISION__/your-image.png` in Markdown.

Use the existing Node dependencies (`npm ci` on a fresh checkout). `npm run
handbook` builds only the content, not the relay. Normal build/bundle commands
also generate a baseline `public/handbook/book.json` in their output.

After the initial relay deployment enables these routes, publishing needs no
relay build, configuration change, restart, or bot disconnect:

**One-time bootstrap:** before editing the deployed content, run
`handbook:stage` from the checkout that produced the deployed handbook. This
retains its exact baseline for the first rollback. Promotion refuses to change
live content if that baseline is missing. The Kudu sidecar cannot reliably read
the application's Run From Package mount, so it must not try to copy the
baseline from `wwwroot`.

```powershell
# From the repository root: EXACTLY test0, not all test instances.
pwsh -NoProfile -File twin-relay\scripts\hotpush.ps1 handbook `
  -Environment test -InstanceId 0

# Upload for later promotion, without changing live content.
pwsh -NoProfile -File twin-relay\scripts\hotpush.ps1 handbook:stage `
  -Environment test -InstanceId 0

# Promote a staged revision, or roll back to a previous revision.
pwsh -NoProfile -File twin-relay\scripts\hotpush.ps1 handbook:promote <64-hex-revision> `
  -Environment test -InstanceId 0
```

Use `-PlanOnly` for a no-write target preview. Existing environment selectors
apply: omitted instance means All in the chosen environment; production
publishing still requires explicit approval. Authentication uses `az login` and
a short-lived Azure management token, not publishing passwords or storage keys.

Each revision is one SHA256-addressed JSON pack (maximum 16 MiB), containing
the homepage, complete guide/index pages, metadata, CSS, favicon and PNG assets. A single file keeps prose
and screenshots consistent and avoids partial directory uploads. The publisher
downloads and validates the staged pack before promotion; the remote step
checks its hash again, takes a publish lock, and atomically renames the active
pointer. An interrupted stage does not change live content. Concurrent promotion
fails rather than racing; if an operator process dies leaving `publish.lock`,
confirm no publish is running before removing that one lock directory.

The pointer lives under `/home/data/public/handbook/active.json`, outside the
read-only Run From Package mount. It is read on every request. Revision-addressed
images keep an already-open chapter working through a publish/rollback.
Promotion retains old revisions and reports `previousRevision`; the initial
staging step retains the bundled baseline for rollback. Old packs are not
automatically pruned. Invalid active content produces a logged 503, never a
silent fallback to unrelated bundled content.

**A later relay deployment does not override an active content revision.**
Publish/promote the desired handbook separately. A missing pointer is the initial
bundled state. New content uses schema 2; schema 1 is still accepted for rollback.
The publisher checks the reader's advertised schema support before activation,
so an old relay cannot accidentally be switched to an unreadable schema-2 pack.

**After this one-time reader update, no relay deploy is needed for homepage or
guide copy, styling, scripts, favicon, guide layout/navigation, or new guides.**
For a new guide, add its Markdown file and manifest entry; every page and TOC is
rebuilt into the pack and the existing generic route serves the new slug.
The relay still owns authentication, the surrounding management-portal shell,
and API behavior; changing those service responsibilities needs a code deploy.

The publishing identity is trusted to publish same-origin HTML/CSS/JavaScript,
just like an application maintainer; it is not delegated to ordinary readers.
This is not a CMS or a public content-upload API.

## Architecture

```
       Teams ←→ [<your-relay>.azurewebsites.net]  ←WS→ [twin-main on user's laptop:7321]
                ├ /api/messages   (multi-bot bot framework)
                ├ /portal/*       (AAD portal)
                └ /twin           (Socket.IO, Entra JWT / jose JWKS)
```

Inbound: Teams hits `/api/messages` with a JWT whose `aud` is the bot's
appId. The SDK's `authorizeJWT` uses the `connections` map (built from
the registry) to verify against the correct `clientId` per request. The
inbound handler picks the right `CloudAdapter` (per botAppId) and forwards
the activity over WebSocket to the owning user's laptop.

Outbound: laptop sends `sendActivity` → the relay uses the bot bound to
the authenticated WebSocket → selects that bot's adapter →
`adapter.continueConversation` mints a Bot Framework token via the bot's
UAMI. Teams enforces that the bot is installed in the target conversation.

## Read-only membership transport

The authenticated `/twin` socket accepts one `readMembers` operation
(`ReadMembersPayload` in `src/relay/types.ts`):

```ts
{ type: 'readMembers', requestId: string, conversationId: string,
  pageSize?: number, continuationToken?: string }
```

It returns the correlated `membersResult` (`MembersResultPayload`):

```ts
{ type: 'membersResult', requestId: string,
  scope?: 'chat' | 'team' | 'channel',
  members?: Array<{ mri: string, displayName: string, aadOid?: string }>,
  memberPage?: { received: number, considered: number, skipped: number, bots: number },
  continuationToken?: string,
  error?: { code: string, message: string, retryAfterMs?: number } }
```

- **chat**: one nonpaged Connector `/members` GET.
- **team**: one `/pagedmembers` GET against an explicit authenticated team ID.
- **channel**: when no authoritative team mapping exists, one `/pagedmembers`
  GET against the stored channel conversation's **exact original ID**, including
  `;messageid=...` for a post. This does **not** claim a complete parent-team,
  private-channel, or shared-channel roster, nor prove notification delivery.

The relay chooses the adapter from the authenticated bot socket and trusts only
its persisted Bot Framework references, not caller-supplied URLs, bot/tenant/team
overrides, archives, or context hints. Bot-partition references still require
matching embedded bot, tenant, conversation, and Teams identities. Legacy group/
channel references without `memberContext` may contain another bot's old address:
member reads can reuse only their exact same-tenant routing, with the complete
service URL pinned to an existing authenticated bot-partition route for the caller.
The temporary read reference carries the current bot, no legacy user/activity,
and no foreign team metadata. The current bot's Connector credential authorizes
the GET; upstream denial remains an error. Personal refs and other bots' current
partitions are not covered by this compatibility rule. A consistent explicit
`memberContext.channelId` + `teamId` on a matching
same-bot/tenant sibling or root can supply the missing team mapping; conflicting
valid mappings fail closed. Canonical channel/post IDs may associate a root UI
request with a stored post, but are **never** converted into invented team IDs
or stripped for the fallback API target. Recovery does not rewrite stored refs
and works again after reloading them. Missing or untrusted refs return
`CONTEXT_UNAVAILABLE`.

Reads consider only the first 200 raw rows by default (request range 50–500),
including nonpaged chats; filtering never pulls later rows to fill the page.
Every decoded page includes `memberPage`: `received` is the whole upstream array
length, `considered` is `min(received, pageSize)`, `skipped` counts malformed user
rows, and `bots` counts filtered `28:` accounts among those considered.
Returned members number `considered - skipped - bots`, including duplicates;
deduplication remains the client's responsibility. `considered < received` or a
continuation signals a limited result. Older relays may omit this metadata.

Mixed valid/malformed rows return the valid members with trimmed names and real
`29:` IDs, without fallback identities or names. Non-object/array rows, invalid
IDs, and missing, blank, wrong-type, overlong or control-containing names are
counted as skipped; absent or invalid optional AAD fields are simply omitted.
If no members survive and
`skipped > 0`, the result carries `NO_USABLE_MEMBERS`, `members: []`, metadata,
and any original continuation (wrapped as the usual bound opaque cursor).
Callers may explicitly continue even that error page; no automatic paging occurs.
Genuine empty arrays or bot-only pages without skipped rows remain successful.
Malformed envelopes, missing/non-array member lists, or invalid cursors fail
without page metadata; whole-body
10,000-row and 2 MiB limits still apply before filtering.

Cursors are opaque,
short-lived and bound to bot, requested conversation, selected source/target,
scope, service URL, and page size. Each call makes at most one GET; callers decide
whether to continue. Reads have a 15-second deadline, a per-bot concurrency/rate
guard and bounded response size. HTTP 400/other upstream failures, 403, 429 and
timeouts return explicit errors; an absent members array is an error.
No activities are sent, no credentials exported, and no
Graph permissions, roster business logic, or local database schema are added.

This relay change can roll out independently: existing clients that never call
`readMembers` are unaffected, including their send/update/reaction paths.
Membership-capable clients must accept and label the new `channel` scope and
allow more than 15 seconds for registry/auth/transport overhead (20 seconds is
recommended). The older PR #329 client only accepts chat/team and safely rejects
`channel` results until its small compatibility patch is applied separately.

## Project layout

```
twin-relay/
├── src/
│   ├── index.ts              # Boot wiring
│   ├── config.ts             # Env vars
│   ├── shared/log.ts
│   ├── relay/                # Multi-bot relay (port of twin-relay/, ownerOid-partitioned)
│   │   ├── auth.ts           #   AAD JWT verifier for /twin WS
│   │   ├── outbound.ts       #   Laptop → Teams: bot-scoped adapter
│   │   ├── refs.ts           #   ConversationReference helpers
│   │   ├── refs-store.ts     #   Persistence for conversation references
│   │   ├── state.ts          #   Per-bot socket, buffer, and reference state
│   │   ├── teams.ts          #   buildTeamsLayer + /api/messages
│   │   ├── types.ts          #   WS protocol
│   │   └── ws.ts             #   /twin namespace
│   ├── registry/             # Azure Table registry; JSON backend for local dev/migration
│   │   ├── backend.ts        #   Storage abstraction
│   │   ├── table-backend.ts  #   AAD-authenticated Azure Table implementation
│   │   ├── json-backend.ts   #   Local development and migration source
│   │   └── bots-repo.ts      #   Typed CRUD
│   └── portal/               # /admin/* pages
│       ├── auth.ts           #   OIDC auth-code+PKCE against shared app reg
│       ├── azure-ops.ts      #   ARM REST via DefaultAzureCredential
│       ├── bot-icon.ts       #   Shared Teams ZIP + portal icon resolver
│       ├── pages.ts          #   Server-rendered HTML
│       ├── routes.ts         #   Express router
│       ├── teams-zip.ts      #   Manifest + icons → zip
│       └── zip-filename.ts   #   Safe ZIP download filename/header
├── public/                   # Default Teams icons
│   ├── default-color.png
│   └── default-outline.png
├── scripts/
│   ├── make-default-icons.mjs
│   ├── copy-static.mjs
│   ├── provision-shared.ps1  # One-time Azure setup
│   └── deploy.ps1            # build + zip + RFP mount (OneDeploy fallback)
├── package.json
├── tsconfig.json
└── README.md
```

## Build / Deploy

```bash
# Local typecheck and build
npm ci
npm run build

# Provision Azure (one-time, parameterized)
node scripts/provision-external.mjs --help

# Deploy a build (parameterized Run-From-Package)
node scripts/deploy-external.mjs --help
```

Provisioning and deployment are fully parameterized (no hardcoded subscription,
tenant, or resource-group defaults) and ensure the `adminsettings` Azure Table
with AAD RBAC.

## Configuration

Set in App Service ▸ Configuration (the provision script does this for
you):

| Key | Value |
|---|---|
| `TWIN_AAD_TENANT_ID` | Your Microsoft Entra tenant ID |
| `TWIN_AAD_AUDIENCE`  | Your shared Entra app registration client ID |
| `TWIN_AAD_REQUIRED_SCOPE` | `twin.connect` |
| `TWIN_PUBLIC_BASE_URL` | `https://<your-relay>.azurewebsites.net` |
| `TWIN_AZURE_SUBSCRIPTION_ID` | Subscription that hosts per-user bots |
| `TWIN_AZURE_RESOURCE_GROUP` | Resource group for per-user bot resources |
| `TWIN_ADMINS` | Comma-separated admin entries. Each is a work email (`user@contoso.com`), a `*@domain` wildcard, or an AAD object id. Empty = no admins. |
| `TWIN_COOKIE_SECRET` | **Deprecated (ignored).** Runtime always generates a process-ephemeral 32-byte CSPRNG signing key |
| `RUNNING_ON_AZURE` | `1` |

### Optional Twin Peer exchange

Peer exchange is disabled unless both authentication settings below are present. Enabling
it also requires the existing Azure Table registry mode and `TWIN_TABLE_ENDPOINT`;
the relay creates instance-scoped `peerrouting`, `peerinbox`, and `peertasks`
tables using token credentials.
The inbox remains durable after laptop disconnects, but delivery is best effort
and is not claimed to be exactly once.

| Key | Meaning |
|---|---|
| `TWIN_PEER_AUDIENCE` | Peer service Entra audience used for Relay→Peer tokens. |
| `TWIN_PEER_RELAY_AUDIENCE` | Relay peer-ingress Entra audience used for Peer→Relay tokens. |

An admin configures the service catalog, explicit management service, and exact
chat/channel-to-service mappings with `GET`/`PUT
/portal/admin/peer-routing`. Only `test` and `prod` service keys are accepted;
an unconfigured or unmapped scope fails closed. Each service has one HTTPS
origin and a distinct Peer managed-identity object ID. Azure Relay deployments
use their system-assigned identity for Relay→Peer calls.

Service URL and caller identity belong only in this persisted catalog, not
duplicate App Settings. Incremental participation is reported by the owning Relay.

Peer→Relay tokens use the relay's existing `TWIN_AAD_AUDIENCE`. No client
secret, storage key, or connection string is supported. Authenticated Teams
messages and positive bot-installation events report participation without a
Connector query. Peer-forwarded messages and removal events never establish it.
There is no startup scan of historical Relay references.

Peer-to-Relay request routing metadata is additive: unknown keys are ignored
for both Messages and Tasks, not interpreted as identity or permissions.
Required and recognized routing fields are still validated. This does not
relax authentication, recipient policy, or the separate Message metadata contract.

The Portal Network excludes personal/unknown scopes. Group chats use a speech
bubble prefix and channels use `#`. Known same-owner Bots on other Relays appear
under the owner, without granting this Relay authority to manage them.

Owned Bot cards contain an **Accept Peer messages** switch. Network eligibility
auto-enables reception once for every existing locally-owned Bot and initializes
new Bots enabled. The Relay records that one-time application only after the
configured management Peer durably confirms the change; failed Bots retry when
the allowlist is saved again or the Relay restarts. A later explicit owner OFF is
preserved across metadata refreshes and restarts. Removing eligibility does not
revoke the saved preference. The owner-authenticated Portal updates the Bot preference on its management Peer
service; the destination Relay checks that authority before admitting either
Peer text or Tasks, including traffic from scope-specific Peer services.
Settings read failures are unavailable, not implicitly enabled. Disabled
reception does not alter Teams-first message display or cancel running work.
Remote owned cards show the observed setting and link to the home Portal to
change it. Registration and capability-card updates preserve the preference.

`POST /peer/membership/probe` accepts `{ botId, scopeId }` only from the Peer
configured for that exact conversation, for a bot registered on this Relay.
It requires an exact bot/tenant/conversation reference (no legacy routing
fallback; a channel thread can derive addressing from another authenticated
reference for the same Bot and channel), then makes one Connector access query with a 15-second timeout, no
pagination or automatic retries. It returns `{ belongs: boolean }`; failed
queries are logged, not exposed as membership error details.

Peer owns the durable relationship graph, ten-minute chat cache and per-bot/chat
probe cooldown. Known-member sends, ACKs and destination delivery never read a
Connector roster. Names come from the stored Bot directory. Participation does
not expire; exit/uninstall revocation remains a TODO. A removed bot can therefore
remain discoverable and receive Peer traffic. Earlier failed outbound ACKs are
not replayed by this change.

Committed text is Teams-first: only a real Teams message ID permits Peer
forwarding. Self-mentions stay in the Teams message but are excluded from Peer
recipients. A later forwarding failure is logged without changing Teams success;
no Relay outbox or automatic replay is added. Explicit legacy text sends use the
same order and return `teamsMessageId` plus `peerStatus`.

Tracked A2A Tasks use two read-only Adaptive Cards in supported chats.
The request card shows the actors and request ID before A2A submission.
Its status is `Submission unconfirmed`, not a submission receipt.
After completion, the result card shows `Completed` and the central Task ID.
If that ID is absent, the card states that it is unavailable instead of substituting a local execution ID.

These are separate event records, not live status cards.
No refresh, cancel, or native bot mention action is present.

The cards use literal `TextRun` values for names and text, without Markdown.
The cards do not interpret or remove handles from Task text.
Raw handles in the body remain visible as literal text.
Each activity has a 24,000-byte JSON limit and an explicit notice for truncated text.
The request text and result Artifact stay unchanged.

Task-card prose and headings use the Teams host default font; headings retain bold emphasis.
For display only, the card uses NO-BREAK SPACE (U+00A0) to preserve indentation and repeated spaces.
Each tab displays as four spaces.
Copied card text can therefore contain U+00A0 spaces.
Use the Task Artifact when exact original whitespace is necessary.

The current Teams-first submission order and result retry rules also stay unchanged.
Current input validation still trims outer whitespace.
The cards do not change this behavior or remove tokens after validation.
Ordinary Peer messages keep their current text, mention parser, and blue name style.

Channel membership is shared across threads, but delivery and runtime sessions
use the exact thread address. A new root post uses its returned Teams ID before
forwarding. Recipient addressing may reuse that Bot's trusted same-channel
reference; it never creates positive membership evidence from Peer traffic.
`GET /peer/channel-metadata` is restricted to the configured Peer caller and a
local Bot with trusted context. Peer caches its authoritative Team/Channel names
separately from manual aliases; Portal prefers an alias, then the cached names.

## How a user onboards

1. Visit `https://<your-relay>.azurewebsites.net/portal` and sign in.
2. Click **Register bot**, give it a name + optional icons, submit.
3. Click **Download Teams zip** and sideload it into Teams (Apps ▸ Manage your apps ▸ Upload a custom app).
4. Copy the **Local Twin config block** into `<repo>/data/config.json` and restart `twin-main`.
5. Message your bot in Teams.

Prerequisite: your account must be on the creator allowlist. If not, the
register page shows your email + OID; ask a Twin admin to add either at
`/portal/admin/creators`. Admins always bypass this gate.

Automatic creation runs as a background operation while the page checks its
status. If the identity PATCH times out, the relay checks the exact UAMI
binding once per minute for up to 15 minutes, without resending the PATCH.
Successful PATCHes continue immediately; other errors remain errors. After a
minute of waiting, the page explains that provisioning is still in progress.

The form blocks repeated submissions (including after consent), and the relay
coalesces concurrent auto-creation requests from the same owner. Request IDs
remain replayable for one hour after completion. Operation status and these
guards are local to a relay process, not durable across restarts or shared
across workers. If status is lost, check the bot list/Azure resources before
retrying; the page does not automatically resubmit creation.

## Telemetry

- `GET /api/health` — returns liveness, deployment markers, and runtime flags
  (`status: 'ok'`, `authValidator: 'jose'`).
- `GET /api/twin/relay-stats` — connected owners, buffered activities,
  cached refs, outbound in-flight
- socket auth logs — privacy-safe events with only validator, outcome,
  `botAppId`, and handshake client version
- Admin Settings — `GET`/`POST /portal/admin/settings` (JSON with
  `Accept: application/json`): shared plain-text **Bot offline auto-reply**,
  presence notifications, Peer controls, and CSP settings. Cloud uses one
  ETag-protected singleton entity in Azure Table `adminsettings`
  (`PartitionKey=portal`, `RowKey=settings`); local development uses
  `admin-settings.json`.
  The offline reply cache refreshes within 30 seconds only when an offline
  message needs it. The default keeps the prior wording and uses
  `{{twinName}}` once for the bot's actual display name; only the first exact
  occurrence is replaced.
  Local development never rewrites `portal-settings.json`.
- Bot availability — the existing `status=active|disabled` remains the owner's
  setting. Optional `adminEnabled=true|false|null` overrides it; null/absent
  inherits status. Owners enable/disable from the bot page; admins set
  inherit/enabled/disabled from Admin Bots. Disabled message activities are
  not forwarded or buffered and receive one direct plain reply naming whether
  owner or admin disabled the bot.

## Logs

`az webapp log tail -g <resource-group> -n <web-app-name>` — filter
on `[inbound]|[outbound]|[ws]|[portal]` to focus.
