// Copyright (c) Microsoft Corporation.
// Licensed under the MIT License.

// Headless tests for the remote-update portal feature (capability reporting +
// the bot-list Update button + sendBotCommand).
//
// Dependency-free: Node's built-in test runner against the COMPILED dist/. No
// Azure/AAD/live socket — exercises state.ts plumbing and pages.ts rendering
// directly. Run with `npm test` (builds first) or `node --test test/`.
//
// Covers:
//   - caps round-trip: what ws.ts writes surfaces via getBotConnectionInfo
//   - caps default to [] for a fresh / unknown bot (back-compat: old agents that
//     never send auth.caps look like "no capabilities", not a crash)
//   - sendBotCommand: false when offline, true + emits when connected
//   - renderBotsList: Version column + Update button gating (offline / no-cap /
//     up-to-date / update-available)

import { test } from 'node:test';
import assert from 'node:assert/strict';
import { getBotState, getBotConnectionInfo, sendBotCommand } from '../dist/relay/state.js';
import { renderBotsList } from '../dist/portal/pages.js';

const session = { oid: 'oid-1', upn: 'xiao@contoso.com', name: 'Xiao P' };

function botRec(botAppId) {
  return {
    botAppId,
    displayName: "Xiao's Twin",
    ownerOid: 'oid-1',
    ownerDisplayName: 'Xiao P',
    ownerUpn: 'xiao@contoso.com',
    status: 'active',
    provisioningMode: 'auto',
    createdAt: Date.now() - 86_400_000,
  };
}

function botsList(connection, latest) {
  const bot = botRec('bot-' + Math.random().toString(36).slice(2));
  return renderBotsList({
    session,
    myBots: [bot],
    myBotsConnections: connection ? { [bot.botAppId]: connection } : {},
    canCreate: true,
    isAdmin: false,
    role: 'creator',
    latestAgentVersion: latest,
  });
}

test('caps round-trip: connect writes caps, getBotConnectionInfo surfaces them', () => {
  const id = 'caps-connect';
  const s = getBotState(id);
  s.socket = { connected: true, id: 'sock1' };
  s.agentVersion = '0.6.2';
  s.caps = ['update'];

  const info = getBotConnectionInfo(id);
  assert.equal(info.connected, true);
  assert.deepEqual(info.caps, ['update']);
});

test('caps default to [] for a fresh bot state (back-compat with old agents)', () => {
  const s = getBotState('caps-fresh');
  assert.deepEqual(s.caps, [], 'new state starts with empty caps');
  const info = getBotConnectionInfo('caps-never-existed');
  assert.deepEqual(info.caps, [], 'unknown bot reports no capabilities, not undefined');
});

test('sendBotCommand: false when the bot is offline (no socket)', () => {
  getBotState('cmd-offline'); // exists but socket=null
  assert.equal(sendBotCommand('cmd-offline', 'update'), false);
  assert.equal(sendBotCommand('cmd-never', 'update'), false);
});

test('sendBotCommand: emits a command frame and returns true when connected', () => {
  const id = 'cmd-online';
  const s = getBotState(id);
  const emitted = [];
  s.socket = { connected: true, id: 'sock1', emit: (ev, msg) => emitted.push({ ev, msg }) };

  const delivered = sendBotCommand(id, 'update');
  assert.equal(delivered, true);
  assert.equal(emitted.length, 1);
  assert.equal(emitted[0].ev, 'command');
  assert.equal(emitted[0].msg.type, 'command');
  assert.equal(emitted[0].msg.command, 'update');
  assert.equal(typeof emitted[0].msg.requestId, 'string');
  assert.ok(emitted[0].msg.requestId.length > 0, 'requestId is populated');
});

test('renderBotsList: has a Version column and shows the running version', () => {
  const html = botsList(
    { connected: true, connectedSince: Date.now() - 1000, ownerUpn: 'x@c.com', agentVersion: '0.6.2', caps: ['update'], lastSeenAt: Date.now() },
    '0.6.2',
  );
  assert.ok(html.includes('<th>Version</th>'), 'Version column header present');
  assert.ok(html.includes('v0.6.2'), 'running version rendered in the row');
});

test('renderBotsList: online + update cap + newer promoted → Update button', () => {
  const html = botsList(
    { connected: true, connectedSince: Date.now() - 1000, ownerUpn: 'x@c.com', agentVersion: '0.6.2', caps: ['update'], lastSeenAt: Date.now() },
    '0.7.0',
  );
  assert.ok(html.includes('aria-label="Update to v0.7.0"'), 'Update action has an accessible name');
  assert.match(html, /<button[^>]+aria-label="Update to v0\.7\.0"[^>]*>Update<\/button>/);
  assert.ok(/action="\/portal\/bots\/[^"]+\/update"/.test(html), 'button posts to the per-bot update route');
});

test('renderBotsList: online + update cap + up to date → "up to date", no button', () => {
  const html = botsList(
    { connected: true, connectedSince: Date.now() - 1000, ownerUpn: 'x@c.com', agentVersion: '0.7.0', caps: ['update'], lastSeenAt: Date.now() },
    '0.7.0',
  );
  assert.ok(html.includes('up to date'), 'up-to-date hint shown');
  assert.ok(!html.includes('aria-label="Update to '), 'no Update button when already current');
});

test('renderBotsList: online agent WITHOUT the update cap → unsupported hint, no button', () => {
  const html = botsList(
    { connected: true, connectedSince: Date.now() - 1000, ownerUpn: 'x@c.com', agentVersion: '0.5.0', caps: [], lastSeenAt: Date.now() },
    '0.7.0',
  );
  assert.ok(html.includes('update unsupported'), 'unsupported hint shown for old agents');
  assert.ok(!html.includes('aria-label="Update to '), 'no Update button for agents lacking the capability');
});

test('renderBotsList: offline bot → no Update button (dash)', () => {
  const html = botsList(
    { connected: false, connectedSince: null, ownerUpn: null, agentVersion: '0.6.2', caps: [], lastSeenAt: Date.now() - 99_000 },
    '0.7.0',
  );
  assert.ok(!html.includes('aria-label="Update to '), 'offline bots never show the Update button');
  assert.ok(!html.includes('update unsupported'), 'offline is not the same as unsupported');
});

test('renderBotsList: Update button carries the async in-place hooks', () => {
  const html = botsList(
    { connected: true, connectedSince: Date.now() - 1000, ownerUpn: 'x@c.com', agentVersion: '0.6.2', caps: ['update'], lastSeenAt: Date.now() },
    '0.7.0',
  );
  // The form is tagged for shell()'s async submit handler and carries the
  // version it's updating FROM (change-detection) + the per-bot poll endpoint.
  // These markup tokens are what the client JS binds to — lock them here.
  assert.ok(/<form[^>]*\bdata-update-form\b/.test(html), 'form marked for the async submit handler');
  assert.ok(html.includes('data-current="0.6.2"'), 'captures the current version for change-detection');
  assert.ok(html.includes('data-latest="0.7.0"'), 'captures the target version');
  assert.ok(/data-poll="\/portal\/bots\/[^"]+\/version"/.test(html), 'poll URL points at the per-bot version endpoint');
  assert.ok(!/onsubmit=/.test(html), 'no inline confirm — the async handler owns the confirm dialog');
});

test('renderBotsList: no async form markup when there is no Update button', () => {
  // data-current="/data-poll=" are emitted ONLY by the rendered update form,
  // never by shell()'s always-present script (it reads via getAttribute), so
  // their absence proves no async form was rendered for these states.
  const upToDate = botsList(
    { connected: true, connectedSince: Date.now(), ownerUpn: 'x@c.com', agentVersion: '0.7.0', caps: ['update'], lastSeenAt: Date.now() },
    '0.7.0',
  );
  assert.ok(!upToDate.includes('data-current="'), 'no async form when already up to date');
  assert.ok(!/data-poll="/.test(upToDate), 'no poll hook when already up to date');

  const unsupported = botsList(
    { connected: true, connectedSince: Date.now(), ownerUpn: 'x@c.com', agentVersion: '0.5.0', caps: [], lastSeenAt: Date.now() },
    '0.7.0',
  );
  assert.ok(!unsupported.includes('data-current="'), 'no async form for agents lacking the cap');

  const offline = botsList(
    { connected: false, connectedSince: null, ownerUpn: null, agentVersion: '0.6.2', caps: [], lastSeenAt: Date.now() - 99_000 },
    '0.7.0',
  );
  assert.ok(!offline.includes('data-current="'), 'no async form for offline bots');
});
