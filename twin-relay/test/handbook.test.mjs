// Copyright (c) Microsoft Corporation.
// Licensed under the MIT License.

import assert from 'node:assert/strict';
import { mkdtempSync, mkdirSync, readFileSync, writeFileSync, rmSync, existsSync } from 'node:fs';
import { tmpdir } from 'node:os';
import { join } from 'node:path';
import test from 'node:test';
import express from 'express';
import { rateLimit } from 'express-rate-limit';
import { promoteHandbook } from '../scripts/promote-handbook.cjs';
import {
  parseHandbook, handbookRevision, handbookBody, handbookToc, loadHandbook,
  loadHandbookAsset, serveHandbookHome, serveHandbookFavicon, serveHandbookJson,
} from '../dist/portal/handbook.js';

const bundled = readFileSync(new URL('../dist/public/handbook/book.json', import.meta.url));
const book = parseHandbook(bundled);

test('complete handbook, canonical guides, single TOC and revision-pinned illustrations', () => {
  assert.equal(book.chapters.length, 27);
  assert.equal(book.homeLabel, 'home');
  assert.equal((book.home.match(/id="handbook"/g) ?? []).length, 1);
  assert.ok(!book.home.includes('<!--HANDBOOK_TOC-->'));
  assert.ok(book.home.includes('<h1 id="hero-title"><span class="h-light">Multiplayer AI,</span><span class="h-heavy">right in <span class="h-ul">Teams.</span></span></h1>'));
  assert.ok(book.home.includes('<h2 id="scenarios-title">See your Twin at work in Teams.</h2>'));
  assert.ok(!book.home.includes('See what another you makes possible.'));
  const index = handbookBody(book, 'a'.repeat(64));
  assert.equal((index.match(/class="hb-toc"/g) ?? []).length, 1, 'index keeps only the sidebar contents');
  assert.ok(index.includes('class="hb-start"'));
  for (const [i, chapter] of book.chapters.entries()) {
    assert.ok(book.home.includes(`/portal/guides/${chapter.slug}`));
    assert.ok(!chapter.html.includes('{{ui}}'), `${chapter.slug} has no unrendered placement marker`);
    const html = handbookBody(book, 'a'.repeat(64), chapter.slug);
    assert.equal((html.match(/<h1>/g) ?? []).length, 1);
    assert.ok(html.includes('aria-current="page"'));
    assert.ok(!html.includes('__HANDBOOK_REVISION__'));
    const pagination = html.match(/<nav class="hb-pagination"[\s\S]*?<\/nav>/)?.[0];
    assert.ok(pagination);
    assert.deepEqual([...pagination.matchAll(/href="\/portal\/guides\/([^"]+)"/g)].map(match => match[1]),
      [book.chapters[i - 1], book.chapters[i + 1]].filter(Boolean).map(c => c.slug));
    for (const [, slug] of chapter.html.matchAll(/href="\/portal\/guides\/([^"#]+)(?:#[^"]*)?"/g)) {
      assert.ok(book.chapters.some(c => c.slug === slug), `chapter link ${slug} exists`);
    }
  }
  assert.ok(book.chapters.find(c => c.slug === 'collaboration').html.includes('Release health'));
  assert.ok(book.chapters.find(c => c.slug === 'add-to-teams').html.includes('/portal/handbook-assets/__HANDBOOK_REVISION__/'));
  assert.equal(handbookBody(book, 'a'.repeat(64), 'missing'), null);
  assert.equal(handbookBody(book, 'a'.repeat(64), '../get-started'), null);
  assert.ok(handbookToc({ chapters: [{ slug: 'safe', title: '<script>', summary: '"&' }] }).includes('&lt;script&gt;'));
});

test('chapter links navigate the source tree on GitHub and the same chapters on the Portal', () => {
  for (const { slug, html } of book.chapters) {
    const source = readFileSync(new URL(`../handbook/${slug}.md`, import.meta.url), 'utf8');
    assert.doesNotMatch(source, /\]\(\/portal\/guides\//, slug);
    assert.doesNotMatch(html, /href="\.\/[^"]+\.md/, slug);
    for (const [, target, suffix = ''] of source.matchAll(/\]\(\.\/([a-z0-9-]+)\.md([?#][^)]*)?\)/g)) {
      assert.ok(book.chapters.some(c => c.slug === target), `${slug}: missing chapter ${target}`);
      assert.ok(html.includes(`href="/portal/guides/${target}${suffix}"`), `${slug}: ${target}`);
    }
  }
});

test('handbook groups its chapters, preserves link order and opens the current category', () => {
  const groups = toc => [...toc.matchAll(/<li class="hb-toc-group"><details( open)?><summary><h2>(.*?)<\/h2><\/summary><ol class="hb-toc-chapters">([\s\S]*?)<\/ol><\/details><\/li>/g)];
  const toc = handbookToc(book, 'suggested-replies');
  const grouped = groups(toc);
  assert.deepEqual(grouped.map(match => match[2]), [
    'Start here', 'Everyday work', 'Collaborate and extend', 'Replies and interaction', 'Safety and help',
  ]);
  assert.deepEqual(grouped.map(match => [...match[3].matchAll(/href="\/portal\/guides\//g)].length),
    grouped.map(match => book.chapters.filter(chapter => chapter.section === match[2]).length));
  assert.deepEqual(grouped.filter(match => match[1]).map(match => match[2]), ['Replies and interaction']);
  assert.deepEqual([...toc.matchAll(/href="\/portal\/guides\/([^"]+)"/g)].map(match => match[1]),
    book.chapters.map(chapter => chapter.slug), 'every chapter appears once, in navigation order');
  assert.deepEqual([...toc.matchAll(/class="hb-number">([^<]+)</g)].map(match => match[1]),
    book.chapters.map((_, i) => String(i + 1).padStart(2, '0')));
  assert.equal((toc.match(/aria-current="page"/g) ?? []).length, 1);
  assert.match(toc, /href="\/portal\/guides\/suggested-replies" aria-current="page"/);
  assert.deepEqual(groups(handbookToc(book)).filter(match => match[1]).map(match => match[2]), ['Start here']);
  for (const chapter of book.chapters) {
    const pageGroups = groups(handbookBody(book, 'a'.repeat(64), chapter.slug));
    assert.deepEqual(pageGroups.filter(match => match[1]).map(match => match[2]), [chapter.section]);
    assert.doesNotMatch(chapter.title, /^Best practice:/i);
  }
  assert.match(handbookToc({ chapters: [{ slug: 'safe', title: '<script>', summary: '"&', section: '<script>' }] }),
    /<h2>&lt;script&gt;<\/h2>/);
});

test('handbook without section metadata keeps the legacy flat contents markup', () => {
  const chapters = [{ slug: 'safe', title: '<script>', summary: '"&', html: '<p>Safe</p>' }];
  assert.equal(handbookToc({ chapters }, 'safe'),
    '<ol class="hb-toc"><li><a href="/portal/guides/safe" aria-current="page"><span class="hb-number">01</span><span><strong>&lt;script&gt;</strong><small>&quot;&amp;</small></span><span aria-hidden="true">&rarr;</span></a></li></ol>');
  for (const schema of [1, 2]) {
    const copy = structuredClone(book);
    copy.schema = schema;
    copy.chapters.forEach(chapter => { delete chapter.section; });
    const old = parseHandbook(Buffer.from(JSON.stringify(copy)));
    assert.ok(old.chapters.every(chapter => chapter.section === undefined));
    assert.doesNotMatch(handbookToc(old), /hb-toc-group|<details/);
    assert.ok(handbookBody(old, 'a'.repeat(64), 'get-started'));
  }
});

test('handbook is concise, removes Everyday use and uses plain chapter titles', () => {
  assert.ok(!book.chapters.some(c => c.slug === 'everyday-use'));
  assert.doesNotMatch(book.home, /href="\/portal\/guides\/everyday-use"/);
  assert.equal(book.chapters.find(c => c.slug === 'collaboration').title, 'Collaborate with colleagues');
  for (const chapter of book.chapters) {
    const prose = readFileSync(new URL(`../handbook/${chapter.slug}.md`, import.meta.url), 'utf8').replace(/^\{\{ui\}\}[ \t]*\r?$/gm, '');
    const words = prose.trim().split(/\s+/).length;
    const budget = chapter.slug === 'security-and-privacy' ? 1700 : 1500;
    assert.ok(words <= budget, `${chapter.slug}: ${words} words exceeds concise chapter budget`);
    assert.doesNotMatch(prose, /What success looks like|Before you begin/);
  }
});

test('feature overview links to focused chapters instead of owning their setup instructions', () => {
  const prose = readFileSync(new URL('../handbook/feature-guide.md', import.meta.url), 'utf8');
  assert.ok(prose.trim().split(/\s+/).length <= 470, 'overview stays short');
  assert.doesNotMatch(prose, /^1\. |^> You:/m, 'setup procedures and dialogues belong in the feature chapters');
  for (const slug of ['context-and-control', 'recurring-work', 'extend-your-twin', 'skills',
    'peer-collaboration', 'message-processing', 'editing-replies', 'suggested-replies', 'progress-messages',
    'receipt-reactions', 'working-hours', 'reply-review', 'test-chats', 'execution-record', 'chat-threads',
    'diagnosis', 'commands-and-controls', 'models-and-runtime', 'access-and-credits', 'updates-and-maintenance']) {
    assert.ok(prose.includes(`](./${slug}.md)`), `${slug}: linked from the overview`);
  }
  for (const slug of ['recurring-work', 'extend-your-twin', 'skills', 'message-processing',
    'editing-replies', 'suggested-replies', 'progress-messages', 'receipt-reactions', 'working-hours', 'reply-review', 'test-chats', 'execution-record']) {
    const detail = readFileSync(new URL(`../handbook/${slug}.md`, import.meta.url), 'utf8');
    assert.ok(detail.includes('Console'), `${slug}: owns its action or configuration location`);
    assert.ok(detail.trim().split(/\s+/).length <= 700, `${slug}: focused detail budget`);
  }
});

test('focused interaction chapters preserve draft-only suggestions, opt-in edits and sandbox limits', () => {
  const prose = slug => readFileSync(new URL(`../handbook/${slug}.md`, import.meta.url), 'utf8');
  assert.match(prose('suggested-replies'), /Nothing is sent yet/);
  assert.match(prose('suggested-replies'), /Send it yourself/);
  assert.doesNotMatch(prose('feature-guide') + prose('suggested-replies'), /Reply with one click|answer with one click/i);
  assert.match(prose('editing-replies'), /off until you turn it on/);
  assert.match(prose('editing-replies'), /only its own earlier Teams replies/);
  assert.match(prose('reply-review'), /processing and cost approval/);
  assert.match(prose('reply-review'), /eligible outgoing replies only/);
  assert.match(prose('reply-review'), /verified owner in a 1:1 chat/);
  assert.doesNotMatch(prose('reply-review'), /test chat/i, 'sandbox prompt trials do not establish live review policy');
  assert.match(prose('test-chats'), /don't post to Teams/);
  assert.match(prose('test-chats'), /Connected MCP tools[\s\S]*can still act on external systems/);
  assert.match(prose('test-chats'), /extra read-only limits/);
  assert.match(prose('test-chats'), /can't propose changes to your real bot settings or change production schedules/);
  assert.match(prose('test-chats'), /doesn't reproduce the permissions of every participant/);
  assert.doesNotMatch(prose('test-chats'), /same context, connected tools and permissions/);
  assert.match(prose('test-chats'), /doesn't remove stored messages, files or saved memory/);
  assert.match(prose('execution-record'), /select Execution record/);
  assert.match(prose('execution-record'), /There's nothing to turn on/);
});

test('Peer setup and help distinguish enablement, reception, authority and availability', () => {
  const chapter = slug => book.chapters.find(c => c.slug === slug).html;
  const collaboration = chapter('peer-collaboration');
  const setup = chapter('get-started');
  const recovery = chapter('troubleshooting');
  const consoleSource = readFileSync(new URL('../../twin-main/src/web/static/app.js', import.meta.url), 'utf8');
  const networkSource = readFileSync(new URL('../src/portal/network-page.ts', import.meta.url), 'utf8');
  const portalSource = readFileSync(new URL('../src/portal/pages.ts', import.meta.url), 'utf8');
  const routesSource = readFileSync(new URL('../src/portal/routes.ts', import.meta.url), 'utf8');
  for (const label of ['Twin Peer Network', 'Mode:', 'On']) assert.ok(consoleSource.includes(label), label);
  assert.ok(networkSource.includes('Accept Peer messages'));
  // Self-service join page at /portal/peer/join.
  assert.match(routesSource, /router\.(?:get|post)\('\/peer\/join'/);
  assert.ok(portalSource.includes('Join Peer Network for my account'), 'the join button exists');
  assert.match(portalSource, /Creator access is required to join/);
  for (const text of ['TWIN_PEER_ENABLED=true', '/portal/peer/join', 'Join Peer Network for my account', 'Creator access',
    'off by default', 'Peer 1.0', 'Peer 2.0 remains opt-in',
    'Twin Peer Network', 'Accept Peer messages',
    'context, tools and permissions', 'not proof it reached the other Twin',
    "work that's already running carries on",
    'Availability varies by Relay and account']) {
    assert.ok(collaboration.includes(text), text);
  }
  // Joining is self-service, so the page must not call it administrator-enabled.
  assert.doesNotMatch(collaboration, /administrator-enabled|Peer is in preview/i);
  assert.doesNotMatch(portalSource, /TWIN PEER NETWORK \/ PREVIEW/);
  assert.ok(portalSource.includes('<p class="muted">TWIN PEER NETWORK</p>'), 'the join page removes the preview badge');
  // Only describe switches that exist in the product today, and skip unexplained jargon.
  assert.doesNotMatch(collaboration, /two separate switches/i);
  assert.doesNotMatch(collaboration, /tracked Tasks?/i, 'the guide never introduces Tasks, so it should not mention them');
  assert.match(collaboration, /href="\/portal\?tab=network"/);
  // Get started only points at the collaboration guide; no duplicated Peer setup.
  assert.match(setup, /<h2>4\. Optional: work with other owners/);
  assert.ok(setup.split('<h2>4.')[1].trim().split(/\s+/).length <= 20, 'setup defers Peer details to its guide');
  assert.doesNotMatch(setup, /Accept Peer messages|Twin Peer Network/);
  // Joining is self-service now; no manual allowlist request in the guides.
  assert.doesNotMatch(collaboration, /Network eligibility allowlist|ask .{0,40}to add you/i);
  assert.doesNotMatch(collaboration, /teams\.microsoft\.com\/l\/chat/);
  // The channel Task error is a hard failure in the relay, so the fix must be findable.
  const peerService = readFileSync(new URL('../src/peer/service.ts', import.meta.url), 'utf8');
  assert.ok(peerService.includes('Channel tracked Tasks are not supported'), 'the error text still exists');
  assert.match(recovery, /Channel tracked Tasks are not supported/);
  assert.match(recovery, /@mention the other Twin instead/);
});

test('schedule guide explains default-on script skips and independent explicit opt-outs', () => {
  const prose = readFileSync(new URL('../handbook/recurring-work.md', import.meta.url), 'utf8');
  assert.match(prose, /By default[\s\S]*no output or fails[\s\S]*skips the model run/);
  assert.match(prose, /turn off the matching skip option/);
  assert.match(prose, /Each option works on its own/);
  assert.match(prose, /without a script gate runs normally/);
  assert.doesNotMatch(prose, /Without those skip options, the run continues/);
});

test('three compact Peer cases describe inputs, outputs and human decisions', () => {
  const prose = readFileSync(new URL('../handbook/peer-collaboration.md', import.meta.url), 'utf8');
  const cases = [...prose.matchAll(/^### ([^\n]+)\n([\s\S]*?)(?=^### |^## |\{\{ui\}\})/gm)];
  assert.equal(cases.length, 3);
  assert.deepEqual(cases.map(c => c[1].trim()), ['Get a second opinion on a change', 'Write a report together', 'Learn a method from an expert']);
  for (const [, title, content] of cases) {
    for (const label of ['**Input:**', '**Output:**']) assert.ok(content.includes(label), `${title}: ${label}`);
    assert.match(content, /\byou (?:decide|accept)\b/i, `${title}: human decision`);
    assert.ok(content.trim().split(/\s+/).length <= 60, `${title}: compact example`);
  }
  assert.match(cases[0][2], /asks for another look/);
  assert.match(cases[1][2], /report, images and review notes/);
  assert.match(cases[2][2], /yours tries it and asks for feedback/);
});

test('Peer has a separate channel-first guide, real pilot contacts and qualified SharePoint sync advice', () => {
  const peer = book.chapters.find(c => c.slug === 'peer-collaboration');
  const colleagues = book.chapters.find(c => c.slug === 'collaboration').html;
  assert.equal(peer.title, 'Twin-to-Twin collaboration');
  assert.match(colleagues, /Jordan asks/);
  assert.match(colleagues, /Priya asks/);
  assert.doesNotMatch(colleagues, /Memory-setting review|Join the internal pilot|hb-peer/);
  assert.match(colleagues, /href="\/portal\/guides\/peer-collaboration"/);
  for (const text of ['A group chat is fine for a first try', 'Teams standard channel', 'a new post for each task',
    'SharePoint site', 'OneDrive', 'it is not instant, and it gives nobody new access']) assert.ok(peer.html.includes(text), text);
  assert.match(peer.html, /href="\/portal\/peer\/join"/, 'self-service join link');
  assert.match(peer.html, /https:\/\/learn\.microsoft\.com\/en-us\/sharepoint\/teams-connected-sites/);
  assert.match(peer.html, /https:\/\/support\.microsoft\.com\/en-us\/sharepoint\/sync\//);
  assert.doesNotMatch(peer.html, /sharepoint-df|dotfiles|OCV/, 'no internal case payload or draft KB sources in the website');
  const figure = peer.html.match(/<figure class="hb-peer"[\s\S]*?<\/figure>/)?.[0];
  assert.ok(figure);
  assert.equal((figure.match(/class="hb-peer-post(?: hb-peer-self)?"/g) ?? []).length, 3);
  for (const text of ['Conversation', 'Shared', 'Page', '3 replies', '5 replies', 'Message in Project - Bots']) assert.ok(figure.includes(text), text);
  assert.match(figure, /<details class="hb-peer-replies">/);
  assert.equal((figure.match(/<li(?: class="hb-peer-final")?>/g) ?? []).length, 5);
  assert.doesNotMatch(figure, /<aside|hb-peer-topics|hb-peer-layout/, 'channel feed has reply threads, not a task sidebar');
  assert.match(figure, /Implementation Twin[\s\S]*?class="hb-peer-mention">@Reviewer Twin/);
  assert.match(figure, /Reviewer Twin[\s\S]*?class="hb-peer-mention">@Implementation Twin/);
  const final = figure.match(/<li class="hb-peer-final">([\s\S]*?)<\/li>/)?.[1];
  assert.ok(final);
  assert.doesNotMatch(final, /hb-peer-mention|@/);
  assert.match(final, /owner decides/);
  assert.doesNotMatch(figure, /no bot mentions|mention-free/i, 'the closing message needs no jargon label');
  assert.doesNotMatch(figure, /<button|<input|style=/, 'no fake controls or inline sizing');
  assert.doesNotMatch(peer.html, /tg-chat|tg-channel|tg-visual/, 'new guide does not inherit the legacy chat layout');
});

test('focused guide copy stays free of authoring notes or obsolete setup terms', () => {
  const html = book.chapters.find(c => c.slug === 'peer-collaboration').html;
  assert.doesNotMatch(html, /\blegacy\b|\bsidecar\b|\bBridge\b|\bC21\b|\bC05\b|\bC02\b|case catalog|build SHA\b|Historical cases|our reasoning|thought process/i);
  for (const chapter of book.chapters) {
    assert.doesNotMatch(chapter.html, /Peer installation|install(?:ing)? (?:the )?(?:Peer|Bridge)|separate Bridge|sidecar/i, `${chapter.slug}: no earlier Peer installation references`);
  }
  assert.doesNotMatch(book.home, /Peer installation|separate Bridge|sidecar/i);
});

test('architecture explains the real message path and guide layouts fit their purpose', () => {
  const architecture = book.chapters.find(c => c.slug === 'how-twin-works').html;
  for (const text of ['Teams', 'Azure Bot Service', 'Twin relay + portal', 'Your machine', 'Copilot', 'WebSocket', 'remotely']) {
    assert.ok(architecture.includes(text), `${text} appears in the architecture`);
  }
  const setup = book.chapters.find(c => c.slug === 'get-started').html;
  assert.ok(setup.startsWith('<h2>1. In the Twin portal</h2>'), 'setup names where each action happens');
  assert.match(setup, /On your own computer/);
  assert.match(setup, /npm run build/);
  const context = book.chapters.find(c => c.slug === 'context-and-control').html;
  assert.match(context, /href="\/portal\/guides\/get-started"/, 'registration remains available through its setup chapter');
  assert.ok(context.indexOf('workspaceDir') > 0 && context.indexOf('workspaceDir') < context.indexOf('class="hb-ui"'));
  const story = book.chapters.find(c => c.slug === 'collaboration').html;
  assert.equal((story.match(/<section class="tg-visual"/g) ?? []).length, 1, 'one primary illustrated scene');
  assert.doesNotMatch(story, /<details|class="hb-ui"|class="tg-add-guide"|id="add-to-teams"/);
  assert.match(story, /href="\/portal\/guides\/add-to-teams"/);
  const recovery = book.chapters.find(c => c.slug === 'troubleshooting').html;
  assert.ok(recovery.startsWith('<h2>No reply</h2>'), 'recovery starts with symptoms, not a decorative UI map');
  assert.doesNotMatch(recovery, /class="hb-ui"/);
});

test('handbook retains key TSG recovery and privacy information without links to the retired page', () => {
  const tsg = book.chapters.find(c => c.slug === 'troubleshooting').html;
  for (const text of ['SHA256', '--onboard', 'auth login',
    'NOT_OWNER', 'BOT_DISABLED', '/portal/guides/updates-and-maintenance', '/logs/']) {
    assert.ok(tsg.includes(text), `${text} migrated from TSG`);
  }
  assert.doesNotMatch(tsg, /\btwin update\b/);
  const security = book.chapters.find(c => c.slug === 'security-and-privacy').html;
  assert.match(security, /AI can make mistakes/);
  assert.match(security, /checks who sent each message/);
  assert.doesNotMatch(tsg, /--bot|--id/);
  assert.match(tsg, /Ask your Twin to analyze the error first/);
  assert.match(tsg, /Windows monthly updates/);
  assert.match(tsg, /Online\/offline notifications/);
  for (const chapter of book.chapters) assert.doesNotMatch(chapter.html, /href="\/portal\/troubleshooting/);
  assert.doesNotMatch(book.chapters.find(c => c.slug === 'add-to-teams').html, /Custom apps blocked/);
});

test('security is in Safety and help and explains real user controls and Copilot sandbox', () => {
  const index = book.chapters.findIndex(c => c.slug === 'security-and-privacy');
  assert.equal(book.chapters[index].section, 'Safety and help');
  assert.ok(book.chapters.findIndex(chapter => chapter.slug === 'test-chats') > index);
  const security = book.chapters[index].html;
  for (const text of ['risk protection is enabled', 'risky requests from non-owners', 'threshold', 'where to add your Twin']) assert.ok(security.includes(text), text);
  assert.doesNotMatch(security, /Add to blacklist|Remove blacklist/);
});

test('access-and-credits chapter documents monthly AI-credit limits and retained history', () => {
  const chapter = book.chapters.find(c => c.slug === 'access-and-credits');
  assert.ok(chapter);
  assert.equal(chapter.section, 'Safety and help');
  for (const text of ['Change limit', 'Change external limit', '00:00 UTC', 'Unlimited', 'Details', '15 minutes']) {
    assert.ok(chapter.html.includes(text), `access-and-credits missing: ${text}`);
  }
  assert.doesNotMatch(chapter.html, /enforces no usage limits/i);
});

test('pack validation rejects unsafe paths, duplicate chapters, incompatible schemas and non-PNG assets', () => {
  const changed = mutate => {
    const copy = structuredClone(book);
    mutate(copy);
    return Buffer.from(JSON.stringify(copy));
  };
  for (const mutation of [
    b => { b.schema = 3; },
    b => { b.chapters[0].slug = '../outside'; },
    b => { b.chapters[0].slug = b.chapters[1].slug; },
    b => { b.chapters[0].html = ''; },
    ...[null, '', '   ', 'a'.repeat(81), 42, false, {}, []].map(section => b => { b.chapters[0].section = section; }),
    b => { b.assets['bad.png'] = Buffer.from('<svg/>').toString('base64'); },
    b => { b.assets['../outside.png'] = Object.values(b.assets)[0]; },
    b => { delete b.chapterPages[b.chapters[0].slug]; },
    b => { b.indexHtml = ''; },
    b => { b.homeLabel = ''; },
    b => { b.faviconSvg = 'not svg'; },
  ]) assert.throws(() => parseHandbook(changed(mutation)));
  assert.throws(() => parseHandbook(Buffer.alloc(16 * 1024 * 1024 + 1)));
});

test('all guide markup is packaged and old schema-one packs still render for rollback', () => {
  assert.equal(book.schema, 2);
  assert.ok(book.indexHtml.includes('hb-start'));
  for (const chapter of book.chapters) assert.ok(book.chapterPages[chapter.slug].includes(chapter.html));
  const old = parseHandbook(Buffer.from(JSON.stringify({
    schema: 1, home: book.home, css: book.css, chapters: book.chapters, assets: book.assets,
  })));
  assert.equal(old.schema, 1);
  assert.match(handbookBody(old, 'a'.repeat(64), 'get-started'), /Get started/);
  assert.equal(handbookBody(old, 'a'.repeat(64), 'missing'), null);
});

test('stage, atomic promotion, first-publish baseline, hot reload, asset retention and rollback', async t => {
  const dir = mkdtempSync(join(tmpdir(), 'twin-handbook-'));
  const oldOverlay = process.env.TWIN_OVERLAY_PUBLIC_DIR;
  process.env.TWIN_OVERLAY_PUBLIC_DIR = dir;
  t.after(() => {
    if (oldOverlay === undefined) delete process.env.TWIN_OVERLAY_PUBLIC_DIR;
    else process.env.TWIN_OVERLAY_PUBLIC_DIR = oldOverlay;
    rmSync(dir, { recursive: true, force: true });
  });
  const root = join(dir, 'handbook');
  mkdirSync(join(root, 'releases'), { recursive: true });
  const a = handbookRevision(bundled);
  assert.equal(loadHandbook().revision, a);
  const bBook = structuredClone(book);
  bBook.home = bBook.home.replace('Twin handbook', 'Updated handbook');
  bBook.chapters[0].html += '<p>New content without a restart.</p>';
  bBook.indexHtml = '<main>Updated guide index __HANDBOOK_REVISION_SHORT__</main>';
  bBook.chapters.push({ slug: 'new-guide', title: 'New guide', summary: 'New page', html: '<p>New guide content</p>' });
  bBook.chapterPages['new-guide'] = '<main>New guide page __HANDBOOK_REVISION__</main>';
  bBook.faviconSvg = bBook.faviconSvg.replace(/#[0-9a-f]{6}/i, '#112233');
  const bytes = Buffer.from(JSON.stringify(bBook));
  const b = handbookRevision(bytes);
  writeFileSync(join(root, 'releases', `${b}.json`), bytes);
  assert.equal(loadHandbook().revision, a, 'staging does not publish');
  assert.throws(() => promoteHandbook(root, b, a), /Stage the currently deployed/);
  assert.equal(existsSync(join(root, 'active.json')), false);
  writeFileSync(join(root, 'releases', `${a}.json`), bundled);

  const app = express();
  app.use(rateLimit({ windowMs: 60_000, limit: 1000 }));
  app.get('/', serveHandbookHome);
  app.get('/favicon.svg', serveHandbookFavicon);
  app.get(['/guides', '/guides/:slug'], serveHandbookJson, (req, res) => {
    const snapshot = loadHandbook();
    const html = handbookBody(snapshot.book, snapshot.revision, req.params.slug);
    if (!html) { res.sendStatus(404); return; }
    res.send(html);
  });
  const server = await new Promise(resolve => { const s = app.listen(0, '127.0.0.1', () => resolve(s)); });
  t.after(() => new Promise(resolve => server.close(resolve)));
  const url = `http://127.0.0.1:${server.address().port}`;
  assert.equal((await fetch(url)).headers.get('x-handbook-revision'), a);
  assert.equal((await fetch(url)).headers.get('x-handbook-schema-max'), '2');
  assert.equal((await fetch(`${url}/guides/new-guide`)).status, 404);
  const contents = await (await fetch(`${url}/guides?format=json`)).json();
  assert.equal(contents.revision, a);
  assert.deepEqual(contents.chapters, book.chapters.map(({ slug, title, summary }) => ({ slug, title, summary })));
  assert.equal(contents.home, undefined);
  assert.equal(contents.assets, undefined);
  const detail = await fetch(`${url}/guides/feature-guide?format=json`);
  assert.equal(detail.headers.get('cache-control'), 'private, no-store');
  const feature = await detail.json();
  assert.equal(feature.revision, a);
  assert.equal(feature.chapter.slug, 'feature-guide');
  assert.equal(feature.chapter.html, book.chapters.find(c => c.slug === 'feature-guide').html.replaceAll('&quot;', '"'));
  const visual = await (await fetch(`${url}/guides/collaboration?format=json`)).json();
  assert.doesNotMatch(visual.chapter.html, /<style|<script|<svg|<path|<img/);
  const missing = await fetch(`${url}/guides/missing?format=json`);
  assert.equal(missing.status, 404);
  assert.equal((await missing.json()).error, 'CHAPTER_NOT_FOUND');
  assert.equal(promoteHandbook(root, b, a).previousRevision, a);
  assert.ok(existsSync(join(root, 'releases', `${a}.json`)), 'first publish retains bundled baseline');
  const response = await fetch(url);
  assert.equal(response.headers.get('x-handbook-revision'), b);
  assert.ok((await response.text()).includes('Updated handbook'));
  assert.equal(loadHandbook().revision, b);
  assert.equal((await (await fetch(`${url}/guides?format=json`)).json()).revision, b);
  assert.equal((await (await fetch(`${url}/guides/new-guide?format=json`)).json()).chapter.html, '<p>New guide content</p>');
  assert.ok(loadHandbook().book.chapters[0].html.includes('without a restart'));
  assert.equal(await (await fetch(`${url}/guides/new-guide`)).text(), `<main>New guide page ${b}</main>`);
  assert.equal(await (await fetch(`${url}/guides`)).text(), `<main>Updated guide index ${b.slice(0, 12)}</main>`);
  const favicon = await fetch(`${url}/favicon.svg`);
  assert.match(favicon.headers.get('content-type'), /image\/svg\+xml/);
  assert.match(await favicon.text(), /#112233/);
  const customAppAsset = loadHandbookAsset(a, 'upload-custom-app.png');
  assert.ok(customAppAsset.length > 20_000);
  assert.deepEqual(customAppAsset.subarray(0, 8), Buffer.from([0x89, 0x50, 0x4e, 0x47, 0x0d, 0x0a, 0x1a, 0x0a]));
  assert.equal(loadHandbookAsset('../bad', 'upload-custom-app.png'), null);
  assert.equal(loadHandbookAsset(a, '../outside.png'), null);
  assert.equal(promoteHandbook(root, b).unchanged, true);

  const before = readFileSync(join(root, 'active.json'), 'utf8');
  assert.throws(() => promoteHandbook(root, 'c'.repeat(64)));
  writeFileSync(join(root, 'releases', `${'d'.repeat(64)}.json`), '{}');
  assert.throws(() => promoteHandbook(root, 'd'.repeat(64)), /checksum/);
  mkdirSync(join(root, 'publish.lock'));
  assert.throws(() => promoteHandbook(root, a));
  rmSync(join(root, 'publish.lock'), { recursive: true });
  assert.equal(readFileSync(join(root, 'active.json'), 'utf8'), before);
  promoteHandbook(root, a);
  assert.equal((await fetch(url)).headers.get('x-handbook-revision'), a);
  assert.equal((await fetch(`${url}/guides/new-guide`)).status, 404);
  assert.ok(loadHandbookAsset(b, 'upload-custom-app.png'), 'old page images survive rollback');
  writeFileSync(join(root, 'active.json'), '{"revision":"../escape"}');
  assert.throws(() => loadHandbook(), /Invalid handbook active revision/);
  assert.equal((await fetch(url)).status, 503, 'bad active content surfaces a failure, not stale success');
  const unavailable = await fetch(`${url}/guides?format=json`);
  assert.equal(unavailable.status, 503);
  assert.equal((await unavailable.json()).error, 'HANDBOOK_UNAVAILABLE');
});
