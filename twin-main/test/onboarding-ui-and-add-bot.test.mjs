// Copyright (c) Microsoft Corporation.
// Licensed under the MIT License.

import test from 'node:test';
import assert from 'node:assert/strict';
import { EventEmitter } from 'node:events';
import { mkdirSync, mkdtempSync, readFileSync, rmSync } from 'node:fs';
import { tmpdir } from 'node:os';
import { join } from 'node:path';
import { buildOnboardLaunch, triggerOnboardNewBot } from '../dist/self-update.js';
import { startServer } from '../dist/server.js';
import { resolveConfigPaths } from '../dist/config.js';
import { openDb, migrate } from '../dist/db.js';
import { ConversationsRepo } from '../dist/repo/conversations.js';
import { EventsRepo } from '../dist/repo/events.js';
import { SETTINGS_ENTRIES, SETTINGS_GROUPS, matchesSetting } from '../src/web/static/settings-navigation.js';
import { computeOnboardingSteps, hasRealTeamsActivity } from '../src/web/static/onboarding-view.js';

test('buildOnboardLaunch builds start --onboard against dataRoot and strips single-bot overrides', () => {
  const launch = buildOnboardLaunch({
    dataRoot: 'C:\\Users\\alice\\.twin\\data',
    execPath: 'C:\\node\\node.exe',
    scriptPath: 'C:\\twin\\dist\\index.js',
    baseEnv: {
      PATH: 'C:\\Windows',
      TWIN_DATA_DIR: 'C:\\legacy\\bot-1',
      TWIN_BOT: 'abc123',
      TWIN_NO_OPEN: '1',
    },
  });
  assert.equal(launch.command, 'C:\\node\\node.exe');
  assert.deepEqual(launch.args, [
    'C:\\twin\\dist\\index.js',
    'start',
    '--onboard',
    '--data-root',
    'C:\\Users\\alice\\.twin\\data',
  ]);
  assert.equal(launch.env.TWIN_DATA_DIR, undefined);
  assert.equal(launch.env.TWIN_BOT, undefined);
  assert.equal(launch.env.TWIN_NO_OPEN, undefined);
  assert.equal(launch.env.PATH, 'C:\\Windows');

  const noOpen = buildOnboardLaunch({
    dataRoot: '/tmp/data',
    execPath: '/usr/bin/node',
    scriptPath: '/opt/twin/dist/index.js',
    noOpen: true,
    baseEnv: {},
  });
  assert.equal(noOpen.env.TWIN_NO_OPEN, '1');
});

test('triggerOnboardNewBot spawns detached hidden process and returns child pid', async () => {
  const calls = [];
  let unrefCalled = false;
  const fakeSpawn = (command, args, options) => {
    calls.push({ command, args, options });
    const child = new EventEmitter();
    child.pid = 42424;
    child.unref = () => { unrefCalled = true; };
    queueMicrotask(() => child.emit('spawn'));
    return child;
  };
  const result = await triggerOnboardNewBot({ dataRoot: '/tmp/twin-root', noOpen: true }, fakeSpawn);
  assert.deepEqual(result, { pid: 42424 });
  assert.equal(calls.length, 1);
  assert.equal(calls[0].args[1], 'start');
  assert.equal(calls[0].args[2], '--onboard');
  assert.equal(calls[0].args[3], '--data-root');
  assert.equal(calls[0].args[4], '/tmp/twin-root');
  assert.equal(calls[0].options.detached, true);
  assert.equal(calls[0].options.stdio, 'ignore');
  assert.equal(calls[0].options.windowsHide, true);
  assert.equal(unrefCalled, true);
});

test('POST /api/onboard-new-bot enforces same-origin, resolves dataRoot, and handles launch failure', async () => {
  const rootDir = mkdtempSync(join(tmpdir(), 'twin-onboard-new-bot-'));
  const stagingDir = join(rootDir, '.onboarding');
  mkdirSync(stagingDir, { recursive: true });
  const launched = [];
  let shouldFail = false;
  let handle;
  try {
    handle = await startServer({
      port: 17891,
      paths: resolveConfigPaths(stagingDir),
      onboarding: true,
      rootDir,
      launchOnboardNewBot: async ({ dataRoot }) => {
        launched.push(dataRoot);
        if (shouldFail) throw new Error('spawn failed');
        return { pid: 9911 };
      },
    });
    const base = `http://127.0.0.1:${handle.port}`;

    const persona = `${base}/api/bot-identity/persona`;
    assert.equal((await fetch(persona)).status, 409);
    assert.equal((await fetch(persona, {
      method: 'PUT', headers: { 'Content-Type': 'application/json' }, body: JSON.stringify({ persona: 'Not configured' }),
    })).status, 409);
    assert.throws(() => readFileSync(join(stagingDir, 'bot-persona.md')), { code: 'ENOENT' });

    const crossSite = await fetch(`${base}/api/onboard-new-bot`, {
      method: 'POST',
      headers: { 'sec-fetch-site': 'cross-site' },
    });
    assert.equal(crossSite.status, 403);
    assert.equal(launched.length, 0);

    // Pre-onboard /api/env-readiness must never emit a 60s max-age cache header
    // (azure.ok=true pre-onboard is only a placeholder until a bundle is imported).
    const preReady = await fetch(`${base}/api/env-readiness`);
    assert.equal(preReady.status, 200);
    assert.equal(preReady.headers.get('cache-control'), 'no-store');

    const ok = await fetch(`${base}/api/onboard-new-bot`, {
      method: 'POST',
      headers: { 'sec-fetch-site': 'same-origin' },
    });
    assert.equal(ok.status, 202);
    const body = await ok.json();
    assert.equal(body.ok, true);
    assert.equal(body.pid, 9911);
    assert.equal(body.dataRoot, rootDir);
    assert.equal(body.command, 'twin start --onboard');
    assert.deepEqual(launched, [rootDir]);

    shouldFail = true;
    const failed = await fetch(`${base}/api/onboard-new-bot`, {
      method: 'POST',
      headers: { 'sec-fetch-site': 'same-origin' },
    });
    assert.equal(failed.status, 500);
    const errBody = await failed.json();
    assert.equal(errBody.ok, false);
    assert.match(errBody.error, /spawn failed/);
  } finally {
    await handle?.close();
    rmSync(rootDir, { recursive: true, force: true });
  }
});

test('Settings search discovers Onboard a new bot under Bot identity & Portal', () => {
  assert.equal(matchesSetting(SETTINGS_ENTRIES.bot, 'onboard'), true);
  assert.equal(matchesSetting(SETTINGS_ENTRIES.bot, 'new bot'), true);
});

test('Unconfigured onboarding hides console chrome, embeds bot list inline, and wires Onboard a new bot', () => {
  const shellCss = readFileSync(new URL('../src/web/static/styles-shell.css', import.meta.url), 'utf8');
  assert.match(shellCss, /html\.console-unconfigured header nav/);
  assert.match(shellCss, /html\.console-unconfigured header \.status/);

  const appSrc = readFileSync(new URL('../src/web/static/app.js', import.meta.url), 'utf8');
  assert.match(appSrc, /if \(!status\.cfgLoaded\) \{\s*renderOnboardingView\(status\);\s*return;\s*\}/);
  assert.ok(!appSrc.includes('openCloudOnboardDialog'), 'onboarding must embed the bot list inline without a modal dialog');
  assert.match(appSrc, /settings-header-onboard-new-bot/);
  assert.match(appSrc, /settings-bot-onboard-new-bot/);
  assert.match(appSrc, /\/api\/onboard-new-bot/);
  assert.match(appSrc, /\/api\/auth\/login/, 'Entra MSAL interactive sign-in action must be wired');
  assert.match(appSrc, /settings-onboarding-checklist/);
  assert.match(appSrc, /get\('\/api\/status',\s*\{\s*cache:\s*'no-store'\s*\}\)/, 'Re-check must refresh live /api/status without cache');
  assert.match(appSrc, /get\('\/api\/env-readiness',\s*\{\s*cache:\s*'no-store'\s*\}\)/, 'Checklist readiness probe must bypass browser HTTP cache');
  assert.match(appSrc, /hasRealTeamsActivity\(liveStatus,\s*convs\)/, 'Step 4 must require real message activity rather than an empty conversation row');

  const onboardingSrc = readFileSync(new URL('../src/web/static/onboarding-view.js', import.meta.url), 'utf8');
  assert.doesNotMatch(onboardingSrc, /\.(?:innerHTML|outerHTML)\b|insertAdjacentHTML/, 'onboarding-view.js must use pure-DOM rendering without HTML sinks');
});

test('Every Settings card rendered in app.js maps to an active SETTINGS_GROUPS section (post-bundle onboarding regression)', () => {
  const appSrc = readFileSync(new URL('../src/web/static/app.js', import.meta.url), 'utf8');
  const activeGroups = new Set(SETTINGS_GROUPS.map(g => g.id));
  const cardKeys = new Set();
  for (const m of appSrc.matchAll(/settingsCard\([^)]*,\s*['"]([a-z0-9-]+)['"]\s*\)/g)) cardKeys.add(m[1]);
  for (const m of appSrc.matchAll(/['"]data-setting['"]:\s*['"]([a-z0-9-]+)['"]/g)) cardKeys.add(m[1]);
  assert.ok(cardKeys.size > 0, 'expected Settings cards in app.js');
  for (const key of cardKeys) {
    const entry = SETTINGS_ENTRIES[key];
    assert.ok(entry, `Settings card "${key}" must exist in SETTINGS_ENTRIES`);
    assert.ok(activeGroups.has(entry.group), `Settings card "${key}" targets removed group "${entry.group}"`);
  }
  assert.doesNotMatch(appSrc, /localSubagentDd/, 'Status card must not render removed localSubagent readiness row');
  assert.doesNotMatch(appSrc, /\/api\/twin\/subagent-tracker\/config/, 'Task progress card must not target removed legacy subagent-tracker route');
});

test('computeOnboardingSteps tracks all 4 self-hosted readiness transitions accurately', () => {
  // Pre-onboard: bundle is current, Copilot CLI reports immediately even before bundle import
  const pre = computeOnboardingSteps(
    { cfgLoaded: false },
    { copilot: { ok: false, detail: 'missing', recover: 'npm install' }, azure: { ok: true, detail: 'ready after bundle' } },
  );
  assert.equal(pre.totalCount, 4);
  assert.equal(pre.completedCount, 0);
  assert.equal(pre.allReady, false);
  assert.deepEqual(pre.steps.map(s => [s.id, s.state]), [
    ['bundle', 'current'],
    ['auth', 'pending'],
    ['copilot', 'action'],
    ['teams', 'pending'],
  ]);
  assert.equal(pre.steps[2].recover, 'npm install');

  // Post-bundle before Entra sign-in (even if signedInAs was optimistically seeded):
  // live readiness.azure.ok === false must surface Action needed + interactive MSAL sign-in
  const needAuth = computeOnboardingSteps(
    { cfgLoaded: true, displayName: 'Atlas', signedIn: true, signedInAs: 'owner@example.test', interactiveAuthAvailable: true, relayConnected: false },
    { copilot: { ok: true, detail: 'installed' }, azure: { ok: false, detail: 'sign-in required', recover: 'twin auth login' } },
  );
  assert.equal(needAuth.completedCount, 2);
  assert.equal(needAuth.steps[1].state, 'action');
  assert.equal(needAuth.steps[1].canSignIn, true);
  assert.equal(needAuth.steps[2].state, 'ready');
  assert.equal(needAuth.steps[3].state, 'pending');

  // Connected but zero chats yet: step 4 is current
  const awaitingChat = computeOnboardingSteps(
    { cfgLoaded: true, displayName: 'Atlas', signedIn: true, signedInAs: 'owner@example.test', relayConnected: true, replyCount: 0 },
    { copilot: { ok: true, detail: 'installed' }, azure: { ok: true, detail: 'signed in' } },
  );
  assert.equal(awaitingChat.completedCount, 3);
  assert.equal(awaitingChat.allReady, false);
  assert.equal(awaitingChat.steps[3].state, 'current');

  // All 4 ready once first conversation/reply observed
  const done = computeOnboardingSteps(
    { cfgLoaded: true, displayName: 'Atlas', signedIn: true, signedInAs: 'owner@example.test', relayConnected: true, replyCount: 1 },
    { copilot: { ok: true, detail: 'installed' }, azure: { ok: true, detail: 'signed in' } },
  );
  assert.equal(done.completedCount, 4);
  assert.equal(done.allReady, true);
  assert.equal(done.steps[3].state, 'ready');

  // Empty conversation rows and system/schedule-only events (eventCount > 0 but
  // inboundUserMessageCount === 0) must not mark Step 4 complete
  assert.equal(hasRealTeamsActivity({ replyCount: 0 }, [{ id: 'c1', eventCount: 0, inboundUserMessageCount: 0 }]), false);
  assert.equal(hasRealTeamsActivity({ replyCount: 0 }, [{ id: 'c1', eventCount: 5, inboundUserMessageCount: 0 }]), false);
  assert.equal(hasRealTeamsActivity({ replyCount: 0 }, [
    { id: 'c1', eventCount: 3, inboundUserMessageCount: 0 },
    { id: 'c2', eventCount: 1, inboundUserMessageCount: 1 },
  ]), true);
  assert.equal(hasRealTeamsActivity({ replyCount: 1 }, []), true);
});

test('EventsRepo.countInboundTeamsUserMessages counts only real inbound Teams user messages', () => {
  const db = openDb(':memory:');
  migrate(db);
  try {
    const convs = new ConversationsRepo(db);
    const events = new EventsRepo(db);
    const convId = '19:user-chat@thread.v2';
    convs.upsertOnActivity({ id: convId, kind: 'personal', displayNameHint: 'Owner 1:1', serviceUrl: 'https://smba.trafficmanager.net/amer/', tenantId: 't1' });

    // Non-Teams / non-user events must NOT be counted
    events.append({ conversationId: convId, source: 'system', actorKind: 'system', kind: 'message', text: 'system notice', raw: {} });
    events.append({ conversationId: convId, source: 'schedule', actorKind: 'system', kind: 'message', text: 'scheduled run', raw: {} });
    events.append({ conversationId: convId, source: 'bot', actorKind: 'bot', kind: 'botPosted', text: 'bot reply', raw: {} });
    events.append({
      conversationId: convId, source: 'user', actorKind: 'user', kind: 'message', text: 'console trigger',
      raw: { event: { provenanceSource: 'web-ui' } },
    });
    assert.equal(events.countByConversation(convId), 4);
    assert.equal(events.countInboundTeamsUserMessages(convId), 0);

    // Real inbound Teams user message IS counted
    events.append({
      conversationId: convId, source: 'user', actorKind: 'user', kind: 'message', text: 'hello from Teams',
      raw: { event: { provenanceSource: 'teams' } },
    });
    assert.equal(events.countInboundTeamsUserMessages(convId), 1);
  } finally {
    db.close();
  }
});
