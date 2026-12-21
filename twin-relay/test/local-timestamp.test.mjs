// Copyright (c) Microsoft Corporation.
// Licensed under the MIT License.

import test from 'node:test';
import assert from 'node:assert/strict';
import { spawnSync } from 'node:child_process';
import { runInNewContext } from 'node:vm';
import { fileURLToPath } from 'node:url';
import { build } from 'esbuild';
import { localTimestampScript } from '../dist/portal/local-timestamp.js';
import { renderBotDetail, renderAdminBots, renderUsersList } from '../dist/portal/pages.js';

function renderTimestamp(script, value) {
  const node = { getAttribute: () => value, textContent: 'unchanged' };
  runInNewContext(script.replace(/^<script>\s*|\s*<\/script>$/gi, ''), {
    document: { querySelectorAll: selector => {
      assert.equal(selector, 'time[data-local-timestamp]');
      return [node];
    } },
  });
  return node.textContent;
}

test('browser-local formatting handles positive, negative, half-hour and event-specific DST offsets', () => {
  const moduleUrl = new URL('../dist/portal/local-timestamp.js', import.meta.url).href;
  for (const [tz, input, expected] of [
    ['Asia/Shanghai', '2026-09-13T09:23:39.115Z', '2026-09-13 17:23:39 (UTC+08:00)'],
    ['Asia/Kolkata', '2026-09-13T09:23:39Z', '2026-09-13 14:53:39 (UTC+05:30)'],
    ['America/New_York', '2026-01-13T09:23:39Z', '2026-01-13 04:23:39 (UTC-05:00)'],
    ['America/New_York', '2026-07-13T09:23:39Z', '2026-07-13 05:23:39 (UTC-04:00)'],
    ['UTC', '2026-09-13T09:23:39Z', '2026-09-13 09:23:39 (UTC+00:00)'],
  ]) {
    const run = spawnSync(process.execPath, ['--input-type=module', '-e',
      `import {localTimestampScript} from ${JSON.stringify(moduleUrl)};
       import {runInNewContext} from 'node:vm';
       import assert from 'node:assert/strict';
       ${renderTimestamp.toString()}
       console.log(renderTimestamp(localTimestampScript(), ${JSON.stringify(input)}));`],
    { env: { ...process.env, TZ: tz }, encoding: 'utf8' });
    assert.equal(run.status, 0, run.stderr);
    assert.equal(run.stdout.trim(), expected);
  }
  for (const value of ['', 'invalid', '2026-09-13', null, undefined, NaN, Infinity]) {
    assert.equal(renderTimestamp(localTimestampScript(), value), 'unchanged');
  }
  assert.match(localTimestampScript(), /querySelectorAll\('time\[data-local-timestamp\]'\)/);
  assert.doesNotMatch(localTimestampScript(), /innerHTML|MutationObserver/);
});

test('deployed keepNames bundle emits a standalone browser script without server helpers', async () => {
  const bundled = await build({
    entryPoints: [fileURLToPath(new URL('../dist/portal/local-timestamp.js', import.meta.url))],
    bundle: true, platform: 'node', format: 'esm', target: 'node20', keepNames: true, write: false,
  });
  const moduleUrl = 'data:text/javascript;base64,' + Buffer.from(bundled.outputFiles[0].text).toString('base64');
  const run = spawnSync(process.execPath, ['--input-type=module', '-e',
    `import {localTimestampScript} from ${JSON.stringify(moduleUrl)};
     import {runInNewContext} from 'node:vm';
     import assert from 'node:assert/strict';
     ${renderTimestamp.toString()}
     console.log(renderTimestamp(localTimestampScript(), '2026-09-13T09:23:39.115Z'));`],
  { env: { ...process.env, TZ: 'Asia/Shanghai' }, encoding: 'utf8' });
  assert.equal(run.status, 0, run.stderr);
  assert.equal(run.stdout.trim(), '2026-09-13 17:23:39 (UTC+08:00)');
});

test('full timestamps and presence history use local display while date-only tables are unchanged', () => {
  const bot = {
    botAppId: 'bot', ownerOid: 'owner', ownerUpn: 'owner@example.test', ownerDisplayName: 'Owner',
    displayName: 'Fixture', status: 'active', createdAt: Date.parse('2026-09-13T09:23:39Z'),
    updatedAt: 1, revision: 'r1', adminEnabled: null, provisioningMode: 'auto',
  };
  const session = { oid: 'owner', upn: bot.ownerUpn, name: 'Owner', exp: 0 };
  const detail = renderBotDetail({
    bot, session, isOwner: true, isAdmin: false, canDeprovision: true, role: 'owner',
    connection: { connected: true, connectedSince: bot.createdAt, caps: [] },
  });
  assert.equal((detail.match(/<time class="muted" data-local-timestamp/g) ?? []).length, 2);
  assert.match(detail, /datetime="2026-09-13T09:23:39.000Z"/);
  assert.match(detail, /time\.textContent = format\(event\.confirmedAt\)/);
  assert.doesNotMatch(detail, /timeZone: 'UTC'/);
  const offline = renderBotDetail({
    bot, session, isOwner: true, isAdmin: false, canDeprovision: true, role: 'owner',
    connection: { connected: false, lastSeenAt: bot.createdAt, caps: [] },
  });
  assert.match(offline, /last seen <time/);
  const table = renderAdminBots({
    session, bots: [bot], fleetConnections: {},
    list: { q: '', sort: 'created', order: 'desc', page: 1, pageSize: 25, total: 1, sortOptions: [] },
  });
  assert.doesNotMatch(table, /<time class="muted" data-local-timestamp/);
  assert.match(table, /title="2026-09-13T09:23:39.000Z">2026-09-13<\/span>/);
});

test('Last sign-in uses browser-local timestamp display and preserves never-signed-in users', () => {
  const lastSeen = Date.parse('2026-09-13T09:23:39Z');
  const row = { displayName: 'Owner', upn: 'owner@example.test', roles: ['owner'], botCount: 1, lastSeen, signInCount: 2 };
  const page = renderUsersList({
    session: { oid: 'owner', upn: row.upn, name: 'Owner', exp: 0 },
    rows: [row, { displayName: 'New user', roles: ['viewer'], botCount: 0 }],
    patterns: [],
    list: { q: '', sort: 'lastSeen', order: 'desc', page: 1, pageSize: 25, total: 2, sortOptions: [] },
  });
  assert.match(page, /<th>Last sign-in<\/th>/);
  assert.match(page, /<time class="muted" data-local-timestamp datetime="2026-09-13T09:23:39.000Z">/);
  assert.equal((page.match(/<time class="muted" data-local-timestamp/g) ?? []).length, 1);
  assert.match(page, /<span class="muted">never<\/span>/);
  assert.equal(row.lastSeen, lastSeen);
});
