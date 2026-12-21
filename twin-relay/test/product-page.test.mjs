// Copyright (c) Microsoft Corporation.
// Licensed under the MIT License.

import assert from 'node:assert/strict';
import { existsSync, readFileSync, statSync } from 'node:fs';
import { join } from 'node:path';
import { runInNewContext } from 'node:vm';
import test from 'node:test';
import { shell } from '../dist/portal/pages.js';
import { resolvePublicDir } from '../dist/shared/public-dir.js';

const publicDir = resolvePublicDir(new URL('../dist/index.js', import.meta.url).href);
const source = readFileSync(new URL('../public/index.html', import.meta.url), 'utf8');
const built = readFileSync(join(publicDir, 'index.html'), 'utf8');
const scenarios = ['context', 'action'];

test('public product page ships unchanged with local assets, Relay CSP compatibility, and valid fragment targets', () => {
  assert.equal(built, source);
  assert.match(built, /<html lang="en">/);
  assert.match(built, /<meta name="viewport"/);
  assert.equal([...built.matchAll(/<h1\b/g)].length, 1);
  assert.doesNotMatch(built, /(?:src|href)="https?:\/\/[^"]+\.(?:js|css|png|jpg|webp|woff2?)"/i);
  assert.doesNotMatch(built, /<meta\b[^>]*http-equiv=["']?content-security-policy/i, 'Relay enforces HTTP CSP with dynamic nonces');
  const githubLinks = [...built.matchAll(/https?:\/\/github\.com\/[^\s"'<>]+/gi)].map((match) => match[0]);
  assert.ok(githubLinks.length > 0, 'homepage retains public GitHub repository link');
  for (const link of githubLinks) {
    assert.ok(
      link === 'https://github.com/microsoft/TwinX' || link.startsWith('https://github.com/microsoft/TwinX/'),
      `unexpected GitHub repository link: ${link}`,
    );
  }
  const templateMarkers = [...built.matchAll(/<!--[A-Z_]+-->/g)].map((match) => match[0]).sort();
  assert.deepEqual(templateMarkers, [
    '<!--CUSTOMIZATION-->',
    '<!--HANDBOOK_TOC-->',
    '<!--HOMEPAGE_ALERT-->',
    '<!--PUBLIC_TABS-->',
  ], 'homepage contains only known public Relay composition slots');
  assert.equal([...built.matchAll(/<script\b/g)].length, 2);
  assert.match(built, /<div class="scenario-toolbar" hidden>/);
  const rendered = JSON.parse(readFileSync(new URL('../dist/public/handbook/book.json', import.meta.url), 'utf8')).home;
  const ids = [...rendered.matchAll(/\bid="([^"]+)"/g)].map((match) => match[1]);
  assert.equal(new Set(ids).size, ids.length, 'all element IDs are unique');
  for (const [, target] of rendered.matchAll(/\bhref="#([^"]+)"/g)) {
    assert.ok(ids.includes(target), `fragment #${target} exists`);
  }
});

test('hero and sharing metadata align with Multiplayer AI copy and serve responsive WebP assets via /portal/media/', () => {
  const headline = built.match(/<h1 id="hero-title">([\s\S]*?)<\/h1>/)?.[1]
    .replace(/<[^>]+>/g, ' ')
    .replace(/\s+([.,!?;:])/g, '$1')
    .replace(/\s+/g, ' ')
    .trim();
  assert.equal(headline, 'Multiplayer AI, right in Teams.');
  assert.ok(built.includes(`<title>TwinX | ${headline}</title>`));
  assert.ok(built.includes(`<meta property="og:title" content="TwinX | ${headline}">`));
  const description = built.match(/<meta name="description" content="([^"]+)"/)?.[1];
  assert.match(description, /open-source AI teammate for Microsoft Teams/);
  assert.match(description, /secretless by default/);
  assert.equal(description, built.match(/<meta property="og:description" content="([^"]+)"/)?.[1]);
  assert.doesNotMatch(built, /Give your team.*another you|See what another you makes possible|superpowers/i);
  assert.match(built, /<picture class="hero-picture">/);
  assert.match(built, /src="\/portal\/media\/hero-team\.webp"/);
  assert.match(built, /srcset="\/portal\/media\/hero-team-mobile\.webp"/);
  assert.doesNotMatch(built, /(?:src|srcset|href)=["']\.\/hero-team(?:-mobile)?\.webp["']/i);
  for (const file of ['hero-team.webp', 'hero-team-mobile.webp']) {
    const assetPath = join(publicDir, 'media', file);
    assert.ok(existsSync(assetPath) && statSync(assetPath).size > 0, `built media asset ${file} exists and is non-empty`);
  }
  assert.match(built, /class="pledge"/);
  assert.match(built, /Split the work\. Ship it together&mdash;with every human in command\./);
});

test('two scenarios have native labeled controls and associated panels', () => {
  assert.match(built, /<legend[^>]*>Choose a TwinX scenario<\/legend>/);
  assert.equal([...built.matchAll(/type="radio" name="scenario"/g)].length, 2);
  assert.equal([...built.matchAll(/class="scenario-panel"/g)].length, 2);
  assert.equal([...built.matchAll(/aria-controls="[^"]+" checked/g)].length, 1);
  for (const scenario of scenarios) {
    assert.ok(built.includes(`id="scenario-${scenario}" aria-controls="${scenario}-panel"`));
    assert.ok(built.includes(`<label for="scenario-${scenario}">`));
    assert.ok(built.includes(`id="${scenario}-panel" aria-labelledby="${scenario}-title"`));
    assert.ok(built.includes(`#scenario-${scenario}:checked ~ .scenario-panels #${scenario}-panel`));
    assert.ok(built.includes(`#scenario-${scenario}:focus-visible ~ .scenario-tabs`));
  }
  assert.match(built, /prefers-reduced-motion: reduce/);
  assert.match(built, /Example conversation/);
  assert.match(built, /id="scenario-rotation"[^>]*aria-controls="context-panel action-panel"/);
  assert.doesNotMatch(built, /scenario-agents|agents-panel|agents-title|scenario-queue|queue-panel|queue-title/);
  assert.match(built, /\.scenario-tabs \{ display: grid; grid-template-columns: repeat\(2, minmax\(0, 1fr\)\)/);
  assert.match(built, /@media \(max-width: 390px\) \{[\s\S]*?\.scenario-tabs \{ grid-template-columns: 1fr; \}/);
});

test('Twin-to-Twin preview presents Coming soon boundaries and links to the self-hosted handbook guide', () => {
  const peer = built.match(/<section class="peer-section" id="twin-to-twin"[\s\S]*?<\/section>/)?.[0];
  assert.ok(peer);
  assert.match(peer, /Different owners\.<br><em>One shared channel\.<\/em>/);
  assert.match(peer, /Coming soon/);
  assert.match(peer, /disabled by default/i);
  assert.equal([...peer.matchAll(/class="t2t-step"/g)].length, 3);
  assert.equal([...peer.matchAll(/class="peer-card(?:\s+\w+)?"/g)].length, 3);
  assert.match(peer, /href="\/portal\/guides\/peer-collaboration"/);
  assert.doesNotMatch(peer, /github\.com\/microsoft\/TwinX\/blob\/main\/twin-relay\/handbook/);
});

test('the handbook has a visible top-navigation entry that scrolls to its contents', () => {
  const navigation = built.match(/<nav class="nav"[\s\S]*?<\/nav>/)[0];
  assert.match(navigation, /<a href="#handbook">Handbook<\/a>/, 'homepage keeps a nav entry to the handbook');
  const rendered = JSON.parse(readFileSync(new URL('../dist/public/handbook/book.json', import.meta.url), 'utf8')).home;
  assert.match(rendered, /id="handbook"/, 'the nav target exists after the contents are composed');
  assert.match(rendered, /class="hb-home-intro"[\s\S]*?href="\/portal\/guides"/);
  assert.match(rendered, /Sign in to read the guides\./, 'sign-in expectation stays with the contents block');
});

test('onboarding retains the portal flow and the signed-in portal links back to its home', () => {
  const navigation = built.match(/<nav class="nav"[\s\S]*?<\/nav>/)[0];
  assert.match(navigation, /<a class="button" href="\/portal">Get started /);
  assert.doesNotMatch(navigation, /Open portal/i);
  const buildLinks = [...built.matchAll(/<a class="button" href="([^"]+)">Build your Twin /g)];
  assert.deepEqual(buildLinks.map(match => match[1]), ['/portal/register']);
  const destinations = [...built.matchAll(/href="(\/[^"]*)"/g)].map((match) => match[1]);
  assert.deepEqual([...new Set(destinations)].sort(), [
    '/',
    '/favicon.svg',
    '/portal',
    '/portal/guides',
    '/portal/guides/collaboration',
    '/portal/guides/peer-collaboration',
    '/portal/media/hero-team-mobile.webp',
    '/portal/media/hero-team.webp',
    '/portal/register',
  ]);
  assert.doesNotMatch(built, /id="quickstart"|id="security"|id="get-started"|Make room for|class="first-mission"|class="steps"|class="setup-note"/);
  assert.match(built, /<!--CUSTOMIZATION-->/);
  assert.match(built, /<!--HANDBOOK_TOC-->/);
  const html = shell('Test', { oid: 'test', upn: 'test@example.test', name: 'Test', exp: Date.now() + 60_000 }, '');
  assert.match(html, /<div id="portal-menu" popover>[\s\S]*?href="\/">Home<\/a>/);
  assert.match(navigation, /See it in action<\/a><a href="#twin-to-twin">Twin-to-Twin<\/a><a href="#your-twin">Teams \+ mobile<\/a><a href="#customize">Customize<\/a><a href="#handbook">Handbook<\/a>/);
  assert.match(built, /rel="icon" type="image\/svg\+xml" href="\/favicon.svg"/);
  assert.match(html, /rel="icon" type="image\/svg\+xml" href="\/favicon.svg"/);
  assert.ok(html.includes('href="/portal"'), 'the portal brand still returns to the bot list');
});

test('inactive scenarios take no layout space while pending messages keep the selected demo stable', () => {
  const css = built.match(/<style>([\s\S]*?)<\/style>/)[1];
  assert.match(css, /\.scenario-panel \{[^}]*display: none;/);
  assert.doesNotMatch(css, /grid-area:\s*1\s*\/\s*1|\.scenario-picker\[data-autoplay\]/);
  assert.match(css, /\.scenario-panel \.message\[data-pending\] \{ visibility: hidden; \}/);
});

test('theme keeps metadata aligned and respects motion preferences', () => {
  const title = built.match(/<title>([^<]+)<\/title>/)?.[1];
  assert.equal(title, built.match(/<meta property="og:title" content="([^"]+)"/)?.[1]);
  assert.match(built, /@media \(prefers-reduced-motion: no-preference\) \{[\s\S]*?\.hero-copy \{ animation: arrive \.55s both; \}/);
  assert.match(built, /@media \(forced-colors: active\) \{\s+\.peer-section \.section-head h2 em, \.teams-copy h2 em \{ background: none; color: CanvasText; \}/);
  assert.match(built, /\.is-offscreen[^{]*\{\s*animation-play-state: paused !important;\s*\}/);
  assert.match(built, /@media \(prefers-reduced-motion: reduce\) \{\s+\*, \*::before, \*::after \{ animation: none !important; transition: none !important; scroll-behavior: auto !important; \}/);
  assert.match(built, /\.typing-dots i \{ animation: typing-dot 900ms ease-in-out infinite; \}/);
  const variables = new Set([...built.matchAll(/(--[\w-]+)\s*:/g)].map((match) => match[1]));
  for (const [, variable] of built.matchAll(/var\((--[\w-]+)\)/g)) {
    assert.ok(variables.has(variable), `theme variable ${variable} is defined`);
  }
});

test('Teams and mobile highlights connect to the existing scenarios and explain the host requirement', () => {
  assert.match(built, /href="#your-twin">Teams \+ mobile/);
  assert.match(built, /id="your-twin" aria-labelledby="teams-title"/);
  assert.match(built, /all-in-one control panel/);
  assert.match(built, /You and your colleagues talk to TwinX/);
  assert.match(built, /Open Teams on your phone/);
  assert.match(built, /your connected machine runs TwinX\.<\/strong> Keep it online/);
  const phone = built.match(/<figure class="mobile-demo"[\s\S]*?<\/figure>/)?.[0];
  assert.ok(phone);
  assert.match(phone, /Example Teams mobile conversation/);
  assert.match(phone, /Research agent/);
  assert.match(phone, /Code agent/);
  assert.match(phone, /Review agent/);
  assert.match(phone, /class="prog-row is-done"/);
  assert.match(phone, /class="prog-row is-working"[\s\S]*?class="prog-bar"/);
  assert.match(phone, /class="prog-row is-next"/);
  assert.match(phone, /class="phone-back" aria-hidden="true"/);
  assert.match(phone, /class="teams-chat-tabs"/);
  assert.match(phone, /class="message self"/);
  assert.match(phone, /class="bot-badge">Bot/);
  assert.match(phone, /<time>9:42 AM<\/time>/);
  assert.match(phone, /class="phone-composer" aria-hidden="true"/);
  assert.match(phone, /class="phone-nav" aria-hidden="true"/);
  assert.equal([...phone.matchAll(/class="phone-screen"/g)].length, 1);
  assert.equal([...phone.matchAll(/class="messages"/g)].length, 1);
  assert.match(phone, /class="phone-island"/);
  assert.match(phone, /class="bot-bubble"[\s\S]*?class="phone-progress"/);
  assert.match(built, /\.phone \{[^}]*width: min\(360px, 100%\); aspect-ratio: 78 \/ 163\.4; min-height: min-content/);
  assert.match(built, /\.phone \.messages \{ flex: 1 0 auto; padding: 10px; \}/);
  assert.match(built, /@container \(max-width: 359px\) \{\s+\.phone \{ aspect-ratio: auto; \}/);
  assert.match(phone, /iPhone 17 Pro Max-inspired display/);
  assert.doesNotMatch(phone, /tabindex|scroll/i);
  assert.doesNotMatch(built, /phone-hinge|duo-caption|duo-hint|Duo-style|iPhone Duo|scroll-snap-type/);
  assert.doesNotMatch(phone, /class="phone-app"/);
  assert.doesNotMatch(phone, /<(?:button|input|a)\b/, 'illustration does not offer nonfunctional controls');
});

test('scenarios prove the headline through one independently readable launch story', () => {
  assert.match(built, /<h2 id="scenarios-title">See your Twin at work in Teams\.<\/h2>/);
  for (const scenario of scenarios) {
    const panel = built.match(new RegExp(`<section class="scenario-panel" id="${scenario}-panel"[\\s\\S]*?</section>`))?.[0];
    assert.ok(panel);
    assert.match(panel, /Thursday/);
    assert.match(panel, /Alex/);
    assert.match(panel, /<figcaption class="demo-foot">Example conversation/);
  }
});

test('shared context helps a colleague in another time zone without impersonating the owner', () => {
  const context = built.match(/<section class="scenario-panel" id="context-panel"[\s\S]*?<\/section>/)?.[0];
  assert.ok(context);
  assert.match(context, /Your know-how\.<br>Even when you&rsquo;re not there\./);
  assert.match(context, /Tuesday &middot; London time/);
  assert.match(context, /<time>9:10 AM<\/time>/);
  assert.match(context, /1:10 AM for Alex in Seattle/);
  assert.match(context, /Using the project context Alex shared/);
  assert.match(context, /Thursday as the provisional target/);
  assert.match(context, /final confirmation stays with Alex/);
  assert.match(context, /class="bot-badge">Bot/);
  const steps = ['Can I put Thursday in the partner brief?', 'Alex&rsquo;s launch notes', 'I can prepare the partner brief now'];
  for (let i = 0; i < steps.length; i++) {
    assert.ok(context.includes(steps[i]), `cross-time-zone demo includes ${steps[i]}`);
    if (i) assert.ok(context.indexOf(steps[i - 1]) < context.indexOf(steps[i]));
  }
});

test('human collaboration completes the launch brief while the owner is away', () => {
  assert.match(built, /<label for="scenario-action"><span>02<\/span>Collaborate with humans<\/label>/);
  const action = built.match(/<section class="scenario-panel" id="action-panel"[\s\S]*?<\/section>/)?.[0];
  assert.ok(action);
  assert.match(action, /Your team keeps moving\.<br>Without you in the middle\./);
  assert.match(action, /TwinX works directly with people in Teams/);
  assert.match(action, /while I&rsquo;m away/);
  assert.equal([...action.matchAll(/class="message self"/g)].length, 1, 'the owner delegates once, without relaying the follow-up');
  const steps = ['prepare the launch brief', '@Sam', 'Signed off.', '<strong>Thursday launch brief</strong>'];
  for (let i = 0; i < steps.length; i++) {
    assert.ok(action.includes(steps[i]), `human collaboration includes ${steps[i]}`);
    if (i) assert.ok(action.indexOf(steps[i - 1]) < action.indexOf(steps[i]));
  }
  assert.match(action, /Design: signed off by Sam/);
  assert.match(action, /Remaining: sign-in validation and release approval/);
  assert.match(action, /Ready for your review, Alex/);
});

test('every scenario places its example messages inside a responsive Teams conversation', () => {
  const demos = [...built.matchAll(/<figure class="demo teams-(group|personal)"[\s\S]*?<\/figure>/g)];
  assert.equal(demos.length, 2);
  assert.deepEqual(demos.map(match => match[1]), ['group', 'group']);
  for (const [html] of demos) {
    assert.match(html, /class="teams-topbar" aria-hidden="true"/);
    assert.match(html, /class="teams-rail" aria-hidden="true"/);
    assert.match(html, /class="teams-chatlist" aria-hidden="true"/);
    assert.match(html, /class="teams-chat-head"/);
    assert.match(html, /class="teams-chat-tabs"/);
    assert.match(html, /class="messages"/);
    assert.match(html, /class="message-name"[^]*?<time>/);
    assert.match(html, /class="bot-badge">Bot/);
    assert.match(html, /class="teams-composer" aria-hidden="true"/);
    assert.doesNotMatch(html, /<(?:button|input|a)\b/, 'scene chrome must not introduce fake controls');
  }
  assert.match(built, /@container \(max-width: 600px\)/);
  assert.match(built, /@container \(max-width: 400px\)/);
});

test('typography has a 12px floor and readable conversation text at every breakpoint', () => {
  const css = built.match(/<style>([\s\S]*?)<\/style>/)[1];
  const sizes = [...css.matchAll(/\bfont(?:-size)?:\s*(?:[^;{}]*?\s)?(\d+(?:\.\d+)?)px/g)];
  assert.ok(sizes.length > 0);
  for (const [declaration, size] of sizes) {
    assert.ok(Number(size) >= 12, `font declaration is too small: ${declaration}`);
  }
  for (const selector of ['.message p', '.demo .message p', '.phone .message p']) {
    const rule = css.slice(css.indexOf(`${selector} {`)).split('}')[0];
    assert.match(rule, /font-size: 14px/);
  }
});

test('main sections share centered viewport layouts without accumulated anchor gaps', () => {
  assert.match(built, /main\.wrap > section \{ min-height: 100svh; padding-block: var\(--section-inset\); \}/);
  assert.match(built, /\.wrap \{ width: min\(1440px, calc\(100% - 64px\)\); margin-inline: auto; \}/);
  assert.match(built, /\.scenarios, \.ct \{ display: flex; flex-direction: column; justify-content: center; \}/);
  assert.match(built, /scroll-padding-top: 0/);
  assert.match(built, /<div class="hero-stage">[\s\S]*?<section class="hero"[\s\S]*?class="pledge"/);
  assert.match(built, /\.hero-stage \{[^}]*min-height: calc\(100svh - var\(--nav-height\)\)/);
  assert.doesNotMatch(built, /padding-top: (?:48|76)px|padding-block: 68px|scroll-snap-type/);
});

test('desktop conversation windows are bounded and keyboard-readable without shrinking text', () => {
  assert.match(built, /@media \(min-width: 1001px\) \{[\s\S]*?height: clamp\(450px, calc\(100svh - 330px\), 720px\)/);
  assert.match(built, /\.scenario-panel \.messages \{[^}]*overflow-y: auto; scrollbar-gutter: stable/);
  assert.equal([...built.matchAll(/class="messages" tabindex="0" role="region" aria-label="Example Teams conversation: [^"]+"/g)].length, 2);
  assert.equal([...built.matchAll(/class="demo-scroll-hint">Scroll to explore/g)].length, 2);
  assert.doesNotMatch(built, /scrollIntoView|zoom:\s*[\d.]/);
});

function rotationFixture(reducedMotion = false) {
  function target(properties = {}) {
    const handlers = new Map();
    return {
      ...properties,
      addEventListener(type, handler) { handlers.set(type, handler); },
      emit(type, event = {}) { handlers.get(type)?.(event); },
    };
  }
  let selected = 0;
  let timer;
  let onIntersection;
  const choices = scenarios.map((_, index) => ({
    get checked() { return selected === index; },
    set checked(value) { if (value) selected = index; },
  }));
  const panes = scenarios.map(() => target({
    scrollTop: 0, scrollHeight: 1800, clientHeight: 240, scrolls: [],
    scrollTo(options) { this.scrollTop = options.top; this.scrolls.push(options); },
  }));
  const conversations = scenarios.map((scenario, scenarioIndex) => {
    const panel = built.match(new RegExp(`<section class="scenario-panel" id="${scenario}-panel"[\\s\\S]*?</section>`))[0];
    return panel.split(/<div class="message(?: self)?">/).slice(1).map((html, i) => {
      const attributes = new Map();
      const classes = new Set();
      const bot = html.includes('class="avatar bot"');
      let indicator;
      return {
        bot,
        parentElement: panes[scenarioIndex],
        offsetTop: i * 220 + 16,
        offsetHeight: 200,
        textContent: 'word '.repeat(i % 2 ? 40 : 8),
        querySelector: () => bot ? {} : null,
        appendChild: child => { indicator = child; },
        get typing() { return !!indicator && !indicator.hidden; },
        setAttribute: (name, value) => attributes.set(name, value),
        removeAttribute: name => attributes.delete(name),
        get pending() { return attributes.has('data-pending'); },
        get hiddenFromAT() { return attributes.get('aria-hidden') === 'true'; },
        get animated() { return classes.has('message-arrived'); },
        classList: {
          remove: name => classes.delete(name),
          toggle: (name, enabled) => enabled ? classes.add(name) : classes.delete(name),
        },
      };
    });
  });
  const picker = target({
    querySelectorAll: selector => selector === '.scenario-radio' ? choices
      : conversations.map(messages => ({ querySelectorAll: () => messages })),
    matches: () => false,
    contains: element => choices.includes(element) || panes.includes(element),
  });
  const control = target();
  const status = {};
  const toolbar = { hidden: true };
  const motion = target({ matches: reducedMotion });
  const fakeEl = () => ({ hidden: false, setAttribute() {}, appendChild() {}, append() {} });
  const document = target({
    hidden: false,
    activeElement: null,
    querySelector: selector => selector === '.scenario-picker' ? picker : toolbar,
    getElementById: id => ({ 'scenario-rotation': control, 'scenario-rotation-status': status })[id],
    createElement: fakeEl,
    createElementNS: fakeEl,
  });
  runInNewContext(built.match(/<script id="scenario-autoplay">([\s\S]*?)<\/script>/)[1], {
    document,
    matchMedia: query => query.includes('reduced-motion') ? motion : { matches: true },
    setTimeout: (callback, delay) => { timer = { callback, delay }; return 1; },
    clearTimeout: () => { timer = undefined; },
    IntersectionObserver: class {
      constructor(callback, options) {
        onIntersection = callback;
        assert.equal(options.threshold, 0, 'tall scenarios must not require a fixed visible percentage');
        assert.equal(options.rootMargin, '-80px 0px');
      }
      observe(element) { assert.equal(element, picker); }
    },
  });
  return {
    picker, choices, conversations, panes, control, status, toolbar, motion, document,
    get selected() { return selected; },
    get delay() { return timer?.delay; },
    inView(visible, ratio = 0.5) { onIntersection([{ isIntersecting: visible, intersectionRatio: visible ? ratio : 0 }]); },
    advance() {
      assert.ok(timer, 'a rotation must be scheduled');
      const { callback } = timer;
      timer = undefined;
      callback();
    },
  };
}

test('autoplay follows messages inside their own pane and starts each playback at the top', () => {
  const page = rotationFixture();
  page.panes[0].scrollTop = 800;
  page.inView(true);
  assert.equal(page.panes[0].scrollTop, 0);
  page.advance();
  assert.equal(page.panes[0].scrollTop, 0, 'first message is already visible');
  page.advance();
  assert.ok(page.panes[0].scrollTop > 0, 'typing or the next message is brought into view');
  assert.equal(page.panes[0].scrolls.at(-1).behavior, 'smooth');
  assert.ok(page.panes.slice(1).every(pane => pane.scrolls.length === 0), 'inactive panes are not moved');
});

test('manual reading pauses autoplay without resetting the reader position', () => {
  for (const event of ['wheel', 'pointerdown']) {
    const page = rotationFixture();
    page.inView(true);
    page.advance();
    page.panes[0].scrollTop = 300;
    page.panes[0].emit(event);
    assert.equal(page.delay, undefined);
    assert.equal(page.panes[0].scrollTop, 300);
    assert.ok(page.conversations[0].every(message => !message.pending && !message.hiddenFromAT));
    assert.equal(page.control.textContent, 'Resume auto-play');
  }
});

test('unbounded small-screen conversations never receive playback scrolling', () => {
  const page = rotationFixture();
  for (const pane of page.panes) pane.clientHeight = pane.scrollHeight;
  page.inView(true);
  for (let i = 0; i < 5; i++) page.advance();
  assert.ok(page.panes.every(pane => pane.scrolls.length === 0));
});

test('long messages start at their beginning and reduced motion keeps scrolling instant', () => {
  const page = rotationFixture(true);
  page.conversations[0][1].offsetHeight = 600;
  page.inView(true);
  page.control.emit('click');
  page.advance();
  page.advance();
  assert.equal(page.panes[0].scrollTop, page.conversations[0][1].offsetTop);
  assert.equal(page.panes[0].scrolls.at(-1).behavior, 'instant');
});

test('messages arrive in order and rotation waits for the final entrance plus reading time', () => {
  const page = rotationFixture();
  assert.equal(page.delay, undefined, 'no timer before the section is visible');
  assert.equal(page.toolbar.hidden, false);
  assert.equal(page.control.textContent, 'Pause auto-play');
  page.inView(true);
  const durations = [];
  for (let scenario = 0; scenario < scenarios.length; scenario++) {
    const messages = page.conversations[scenario];
    let duration = 0;
    assert.equal(page.delay, 450);
    assert.ok(messages.every(m => m.pending && m.hiddenFromAT));
    for (let i = 0; i < messages.length; i++) {
      duration += page.delay;
      page.advance();
      if (messages[i].bot) {
        assert.equal(messages.filter(m => !m.pending).length, i);
        assert.ok(messages[i].typing, 'bot typing appears inside the pending Teams message');
        assert.equal(page.delay, 1800);
        duration += page.delay;
        page.advance();
        assert.equal(messages[i].typing, false);
      }
      assert.equal(page.selected, scenario, 'never rotates mid-conversation');
      assert.equal(messages.filter(m => !m.pending).length, i + 1);
      assert.ok(!messages[i].hiddenFromAT);
      assert.ok(messages[i].animated);
    }
    assert.match(page.status.textContent, /Conversation complete/);
    assert.ok(page.delay >= 3850, 'final message has entrance + at least 3.5 seconds to read');
    duration += page.delay;
    durations.push(duration);
    page.advance();
    assert.equal(page.selected, (scenario + 1) % scenarios.length);
  }
  assert.ok(durations[1] > durations[0], 'the longer collaboration scenario gets more playback time');
});

test('hover does not suppress playback; visibility freezes progress and explicit pause shows all', () => {
  const page = rotationFixture();
  page.inView(true);
  page.advance();
  assert.equal(page.conversations[0].filter(m => !m.pending).length, 1);
  const delay = page.delay;
  page.picker.emit('pointerenter', { pointerType: 'touch' });
  assert.equal(page.delay, delay, 'touch does not leave a sticky hover pause');
  page.picker.emit('pointerenter', { pointerType: 'mouse' });
  assert.equal(page.delay, delay, 'a mouse resting over the demo must not hide its typing sequence');
  page.picker.emit('pointerleave');
  assert.equal(page.delay, delay);
  page.document.hidden = true;
  page.document.emit('visibilitychange');
  assert.equal(page.delay, undefined);
  page.document.hidden = false;
  page.document.emit('visibilitychange');
  assert.equal(page.delay, delay);
  page.inView(false);
  assert.equal(page.delay, undefined);
  page.inView(true);
  assert.equal(page.delay, delay);
  assert.equal(page.conversations[0].filter(m => !m.pending).length, 1, 'no catch-up or replay after returning');
  page.control.emit('click');
  assert.equal(page.delay, undefined);
  assert.equal(page.control.textContent, 'Resume auto-play');
  assert.ok(page.conversations.flat().every(m => !m.pending && !m.hiddenFromAT));
  page.inView(false);
  page.inView(true);
  assert.equal(page.delay, undefined, 'scrolling must not undo an explicit pause');
  page.control.emit('click');
  assert.equal(page.delay, 450, 'explicit resume replays this conversation');
});

test('typing is cancelled on pause/manual selection and hidden while the demo is out of view', () => {
  const page = rotationFixture();
  page.inView(true);
  page.advance();
  page.advance();
  assert.ok(page.conversations[0][1].typing);
  page.inView(false);
  assert.equal(page.delay, undefined);
  assert.equal(page.conversations[0][1].typing, false);
  page.inView(true);
  assert.ok(page.conversations[0][1].typing);
  page.choices[1].checked = true;
  page.picker.emit('change');
  assert.ok(page.conversations.flat().every(m => !m.typing && !m.pending));
  assert.equal(page.delay, undefined);
});

test('tall scenarios still auto-play when less than 35 percent fits on screen', () => {
  const page = rotationFixture();
  page.inView(true, 0.2);
  assert.equal(page.delay, 450);
  page.inView(false);
  assert.equal(page.delay, undefined);
});

test('keyboard focus and manual selection pause until an explicit resume', () => {
  const page = rotationFixture();
  page.inView(true);
  page.document.activeElement = page.choices[0];
  page.picker.emit('focusin');
  assert.equal(page.delay, undefined);
  page.document.activeElement = null;
  page.inView(true);
  assert.equal(page.delay, undefined, 'leaving focus does not restart playback');
  const last = scenarios.length - 1;
  page.choices[last].checked = true;
  page.picker.emit('change');
  assert.equal(page.delay, undefined);
  assert.ok(page.conversations[last].every(m => !m.pending), 'manual selection is immediately readable');
  page.control.emit('click');
  assert.equal(page.delay, 450, 'resume starts the selected conversation from its first message');
  for (let i = 0; i < 10 && page.selected === last; i++) page.advance();
  assert.equal(page.selected, 0);
});

test('reduced motion defaults to paused and responds to preference changes', () => {
  const page = rotationFixture(true);
  page.inView(true);
  assert.equal(page.delay, undefined);
  assert.equal(page.control.textContent, 'Resume auto-play');
  assert.ok(page.conversations.flat().every(m => !m.pending));
  page.control.emit('click');
  assert.equal(page.delay, 450, 'explicit playback remains available');
  page.advance();
  assert.equal(page.conversations[0][0].animated, false, 'no entrance animation with reduced motion');
  page.motion.emit('change');
  assert.equal(page.delay, undefined);
  assert.ok(page.conversations.flat().every(m => !m.pending));
  page.motion.matches = false;
  page.motion.emit('change');
  assert.equal(page.delay, undefined, 'turning off reduced motion must not undo the pause');
});

test('inline scripts avoid Trusted Types DOM XSS sinks and inline event handlers', () => {
  const rendered = JSON.parse(readFileSync(new URL('../dist/public/handbook/book.json', import.meta.url), 'utf8')).home;
  assert.doesNotMatch(rendered, /\son[a-z]+\s*=/i, 'no inline event handlers');
  assert.doesNotMatch(rendered, /\sstyle\s*=/i, 'no inline style attributes');
  const lower = rendered.toLowerCase();
  const scripts = [];
  for (let pos = 0; ;) {
    const start = lower.indexOf('<script', pos);
    if (start === -1) break;
    const bodyStart = lower.indexOf('>', start);
    assert.ok(bodyStart !== -1, 'script open tag closed');
    const end = lower.indexOf('</script', bodyStart + 1);
    assert.ok(end !== -1, 'script closing tag present');
    scripts.push(rendered.slice(bodyStart + 1, end));
    pos = end + '</script'.length;
  }
  assert.equal(scripts.length, 3, 'scenario-autoplay, motion-choreography, and customization-demo');
  for (const body of scripts) {
    assert.doesNotMatch(body, /\b(?:innerHTML|outerHTML|insertAdjacentHTML|document\.write|eval|Function)\b/);
  }
});

test('motion-choreography advances Twin-to-Twin preview steps and respects reduced motion', () => {
  function runMotion(reducedMotion) {
    const createHandlers = () => {
      const map = new Map();
      return {
        addEventListener(type, fn) { map.set(type, fn); },
        emit(type, ev = {}) { map.get(type)?.(ev); },
      };
    };
    const makeEl = (extra = {}) => {
      const attrs = new Map();
      const classes = new Set();
      return {
        ...createHandlers(),
        dataset: {},
        hidden: false,
        style: { setProperty() {} },
        getBoundingClientRect: () => ({ top: 0, left: 0, width: 400, height: 400 }),
        setAttribute: (k, v) => attrs.set(k, v),
        getAttribute: (k) => attrs.get(k) ?? null,
        classList: {
          add: (c) => classes.add(c),
          remove: (c) => classes.delete(c),
          contains: (c) => classes.has(c),
          toggle: (c, on) => (on ? classes.add(c) : classes.delete(c)),
        },
        ...extra,
      };
    };
    const stepButtons = [1, 2, 3].map((n) => makeEl({ dataset: { step: String(n) } }));
    const stepsGroup = makeEl({ hidden: true });
    const replayBtn = makeEl({ hidden: true });
    const caption = makeEl();
    const stage = makeEl({
      dataset: { step: '3' },
      querySelector: (sel) => (sel === '.t2t-steps' ? stepsGroup : sel === '.t2t-caption' ? caption : null),
      querySelectorAll: (sel) => (sel === '.t2t-step' ? stepButtons : []),
    });
    const root = makeEl();
    const motion = { ...createHandlers(), matches: reducedMotion };
    const timers = [];
    const observers = [];
    const doc = {
      documentElement: root,
      hidden: false,
      querySelector: (sel) => (sel === '.t2t-stage' ? stage : null),
      querySelectorAll: (sel) => (sel === '.t2t-stage, .mobile-demo, .scenario-panels' ? [stage] : []),
      getElementById: (id) => (id === 't2t-replay' ? replayBtn : null),
    };
    const win = {
      ...createHandlers(),
      document: doc,
      innerHeight: 900,
      matchMedia: (q) => (q.includes('reduced-motion') ? motion : { matches: false }),
      setTimeout: (fn, delay) => { timers.push({ fn, delay }); return timers.length; },
      clearTimeout: () => {},
      requestAnimationFrame: (fn) => fn(),
      IntersectionObserver: class {
        constructor(cb) { this.cb = cb; observers.push(this); }
        observe(el) { this.el = el; }
        unobserve() {}
      },
    };
    win.window = win;
    runInNewContext(built.match(/<script id="motion-choreography">([\s\S]*?)<\/script>/)[1], win);
    return { stage, stepButtons, stepsGroup, replayBtn, caption, timers, observers };
  }

  const reduced = runMotion(true);
  assert.equal(reduced.stage.dataset.step, '3');
  assert.equal(reduced.stepsGroup.hidden, false);
  assert.equal(reduced.replayBtn.hidden, true);
  assert.equal(reduced.stepButtons[2].getAttribute('aria-pressed'), 'true');

  const animated = runMotion(false);
  assert.equal(animated.stage.dataset.step, '1');
  const stageObs = animated.observers.filter((o) => o.el === animated.stage);
  assert.equal(stageObs.length, 2, 'off-screen visibility observer and step-player observer');
  stageObs[0].cb([{ isIntersecting: true, target: animated.stage }]);
  stageObs[1].cb([{ isIntersecting: true, target: animated.stage }]);
  assert.equal(animated.stage.dataset.step, '1');
  animated.timers.at(-1).fn();
  assert.equal(animated.stage.dataset.step, '2');
  animated.timers.at(-1).fn();
  assert.equal(animated.stage.dataset.step, '3');
  animated.stepButtons[0].emit('click');
  assert.equal(animated.stage.dataset.step, '1');
  assert.equal(animated.caption.getAttribute('aria-live'), 'polite');
  animated.replayBtn.emit('click');
  assert.equal(animated.stage.dataset.step, '1');
});
