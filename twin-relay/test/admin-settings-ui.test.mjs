// Copyright (c) Microsoft Corporation.
// Licensed under the MIT License.

import assert from 'node:assert/strict';
import test from 'node:test';

import { renderAdminBots, renderAdminSettings, renderBotDetail, renderBotsList, renderRegisterForm } from '../dist/portal/pages.js';

const session = { oid: 'admin', upn: 'admin@example.test', name: 'Admin', exp: 0 };
const bot = {
  botAppId: 'bot', ownerOid: 'owner', ownerUpn: 'owner@example.test',
  ownerDisplayName: 'Owner', displayName: 'Bot', status: 'disabled',
  createdAt: 1, updatedAt: 1,
  adminEnabled: true, revision: 'etag-1',
  iconColor: null, iconOutline: null, presetSlug: null,
  provisioningMode: 'auto',
};
const connection = {
  connected: false, connectedSince: null, ownerUpn: null,
  agentVersion: null, caps: [], lastSeenAt: null,
};

test('Admin Settings renders offline reply, Peer and presence controls', () => {
  const html = renderAdminSettings({
    session,
    botOfflineAutoReply: 'The bot is offline.',
    revision: 'local:3',
    maxOfflineReplyLength: 2000,
  });

  assert.match(html, /name="botOfflineAutoReply"/);
  assert.doesNotMatch(html, /name="teamsManifestTemplate"/);
  assert.match(html, /href="\/portal\/admin\/manifest-templates"/);
  assert.match(html, /Templates have their own Save and Enable actions/);
  assert.match(html, /\{\{twinName\}\}/);
  assert.ok(!html.includes('Legacy connected'));
  assert.match(html, /type="hidden" name="presenceNotificationsEnabled" value="off"/);
  assert.match(html, /type="checkbox" name="presenceNotificationsEnabled" value="on">/);
  assert.match(html, /type="hidden" name="connectorFallbackEnabled" value="off"/);
  assert.match(html, /type="checkbox" name="connectorFallbackEnabled" value="on">/);
  assert.match(html, /immediately after Save, without a restart/);
  assert.doesNotMatch(html, /State tracking, target resolution|Your saved preference|no backfill/);
  assert.match(html, /name="presenceRetentionDays" type="number" min="1" max="365" step="1" required value="7"/);
  assert.match(html, /name="presenceMaxRecordsPerBot" type="number" min="1" max="10000" step="1" required value="100"/);
  assert.match(html, /Both limits apply\./);
  const peerRow = html.match(/<h3>Twin Peer messages<\/h3>([\s\S]*?)<h3>Connector 401 fallback<\/h3>/)?.[1];
  assert.ok(peerRow, 'rate controls stay with the existing Peer traffic control');
  assert.match(peerRow, /type="hidden" name="peerMessageRateLimitEnabled" value="off"/);
  assert.match(peerRow, /name="peerMessageRateLimitEnabled" value="on" checked/);
  assert.match(peerRow, /for="peerMessageRateLimitPerHour"/);
  assert.match(peerRow, /id="peerMessageRateLimitPerHour" name="peerMessageRateLimitPerHour" type="number" min="1" step="1" required value="60"/);
  const customPeer = renderAdminSettings({
    session, botOfflineAutoReply: 'Offline.',
    revision: 'local:4', maxOfflineReplyLength: 2000,
    peerMessageRateLimitEnabled: false, peerMessageRateLimitPerHour: 120,
  });
  assert.match(customPeer, /name="peerMessageRateLimitEnabled" value="on">/);
  assert.match(customPeer, /id="peerMessageRateLimitPerHour"[^>]+value="120"/);
  assert.match(renderAdminSettings({
    session, botOfflineAutoReply: 'Offline.',
    revision: 'local:4', maxOfflineReplyLength: 2000,
    presenceRetention: { retentionDays: 10, maxRecordsPerBot: 22 },
  }), /name="presenceMaxRecordsPerBot"[^>]+value="22"/);
  assert.match(renderAdminSettings({
    session, botOfflineAutoReply: 'Offline.',
    revision: 'local:4', maxOfflineReplyLength: 2000, presenceNotificationsEnabled: true,
  }), /name="presenceNotificationsEnabled" value="on" checked/);
  assert.match(renderAdminSettings({
    session, botOfflineAutoReply: 'Offline.',
    revision: 'local:4', maxOfflineReplyLength: 2000, connectorFallbackEnabled: true,
  }), /name="connectorFallbackEnabled" value="on" checked/);
});

test('owner list reuses the detail bell, with per-bot revision and admin gate', () => {
  const render = (enabled) => renderBotsList({
    session: { ...session, oid: 'owner' },
    myBots: [{ ...bot, presenceNotificationsEnabled: true }, { ...bot, botAppId: 'second', presenceNotificationsEnabled: false }],
    canCreate: true, isAdmin: false, role: 'owner',
    presenceNotificationsGloballyEnabled: enabled,
  });
  const html = render(true);
  assert.doesNotMatch(html, /<th>Notifications<\/th>/);
  assert.match(html, /<th class="col-actions">Actions<\/th>/);
  assert.match(html, /<td class="col-actions presence-control" data-presence-panel/);
  assert.match(html, /<\/a>\s*<label class="presence-bell"[\s\S]*?<\/label>\s*<\/div>/);
  assert.equal((html.match(/class="presence-toast" data-presence-toast/g) || []).length, 1);
  assert.match(html, /class="table-scroll" role="region" aria-label="Your bots" tabindex="0"/);
  assert.equal((html.match(/class="presence-bell" data-presence-bell/g) || []).length, 2);
  assert.match(html, /data-preference-url="\/portal\/bots\/second\/presence-notifications"/);
  assert.match(html, /data-revision="etag-1" data-can-edit="true" data-admin-enabled="true"/);
  assert.match(html, /data-presence-toggle checked\s+aria-label=/);
  assert.doesNotMatch(html, /data-presence-toggle checked disabled/);
  assert.match(render(false), /data-presence-toggle checked disabled/);
  assert.match(html, /prefers-reduced-motion: reduce/);
});

test('My bots distinguishes never-connected setup from a previously connected offline bot', () => {
  const first = { ...bot, botAppId: 'new-bot', displayName: 'New bot' };
  const second = { ...bot, botAppId: 'known-bot', displayName: 'Known bot' };
  const html = renderBotsList({
    session: { ...session, oid: 'owner' },
    myBots: [first, second],
    myBotsConnections: {
      'new-bot': { connected: false, connectedSince: null, ownerUpn: null, lastSeenAt: null },
      'known-bot': { connected: false, connectedSince: null, ownerUpn: null, lastSeenAt: Date.now() - 60_000 },
    },
    canCreate: true,
    isAdmin: false,
    role: 'owner',
  });
  const rows = html.match(/<tr data-agent-version=[\s\S]*?<\/tr>/g);
  assert.equal(rows.length, 2);
  assert.match(rows[0], /data-roster-item="new"[\s\S]*Not connected[\s\S]*href="\/portal\/bots\/new-bot#connection-setup"/);
  assert.match(rows[1], /data-roster-item="offline"[\s\S]*Offline[\s\S]*href="\/portal\/bots\/known-bot#connection-setup"/);
  assert.ok(rows.every(row => !row.includes('aria-label="Open Console"')));
});

test('owner presence preference stays checked when globally disabled; non-owner admins cannot edit it', () => {
  const render = (isOwner, globallyEnabled) => renderBotDetail({
    session, bot: { ...bot, presenceNotificationsEnabled: true },
    isOwner, isAdmin: !isOwner, canDeprovision: true, role: isOwner ? 'owner' : 'admin', connection,
    presenceNotificationsGloballyEnabled: globallyEnabled,
  });
  const disabled = render(true, false);
  assert.match(disabled, /data-presence-toggle checked disabled/);
  assert.match(disabled, /data-revision="etag-1"/);
  assert.match(disabled, /data-preference-url="\/portal\/bots\/bot\/presence-notifications"/);
  assert.match(disabled, /data-presence-panel[\s\S]*data-presence-toggle[\s\S]*<details id="management">[\s\S]*data-presence-events/);
  assert.match(disabled, /<details [^>]*id="bot-info">[\s\S]*?Bot App ID[\s\S]*?<\/details>/);
  assert.match(disabled, /<details [^>]*id="privacy">[\s\S]*?security-and-privacy[\s\S]*?<\/details>/);
  assert.doesNotMatch(disabled, /<h2>Presence notifications<\/h2>|Save preference|View recent online\/offline records/);
  assert.doesNotMatch(disabled, /href="\/portal\/bots\/bot\/presence-events"/);
  assert.match(disabled, /role="region" aria-label="Online\/offline history \(local time with UTC offset\)" tabindex="0"/);
  assert.match(render(true, true), /data-presence-toggle checked\s+aria/);
  assert.match(render(true, true), /data-presence-disabled hidden/);
  for (const globallyEnabled of [true, false]) {
    assert.ok(render(true, globallyEnabled).includes('Add this bot to your personal chat to receive notifications.'));
    assert.match(render(true, globallyEnabled), /aria-describedby="presenceNotificationsHelp presenceDisabledHint"/);
  }
  assert.doesNotMatch(render(false, true), /action="\/portal\/bots\/bot\/presence-notifications"/);
  assert.match(render(false, true), /data-presence-toggle checked disabled/);
});

test('Admin Bots shows delivery Status and admin overrides cleanly', () => {
  const html = renderAdminBots({
    session,
    bots: [bot],
    fleetConnections: { bot: connection },
    list: {
      q: '', sort: 'created', order: 'desc', page: 1, pageSize: 25,
      total: 1, sortOptions: [{ value: 'created', label: 'Created' }],
    },
  });

  assert.match(html, /<th class="nowrap">Status\s*<\/th>/);
  assert.doesNotMatch(html, /<th class="nowrap">Access<\/th>/);
  assert.match(html, /<span class="badge active">Enabled<\/span>/);
  assert.match(html, /Admin override; owner disabled/);
  assert.match(html, /name="override"/);
  assert.match(html, /aria-label="Admin override"/);
  assert.match(html, /value="enabled" selected>Enabled/);
  assert.doesNotMatch(html, />active<\/span>/);
  assert.match(html, /class="table-scroll" role="region" aria-label="Bots table" tabindex="0"/);
  assert.match(html, /<table class="fleet dense-admin">/);
  assert.match(html, /<th class="col-actions" scope="col">Manage<\/th>/);
  assert.match(html, /table\.fleet\.dense-admin \{ overflow: visible; border-collapse: separate; border-spacing: 0; \}/);
  assert.match(html, /table\.fleet\.dense-admin \.col-actions \{ position: sticky; right: 0; z-index: 1; background: var\(--bg-elev\);/);
  assert.match(html, /table\.fleet\.dense-admin th\.col-actions \{ z-index: 2; background: var\(--bg-elev2\);/);
  assert.match(html, /table\.fleet\.dense-admin tbody tr:hover td\.col-actions \{ background: var\(--bg-hover\);/);

  const adminDisabled = renderAdminBots({
    session,
    bots: [{ ...bot, status: 'active', adminEnabled: false }],
    fleetConnections: { bot: connection },
    list: {
      q: '', sort: 'created', order: 'desc', page: 1, pageSize: 25,
      total: 1, sortOptions: [{ value: 'created', label: 'Created' }],
    },
  });
  assert.match(adminDisabled, /<td class="status-admin-disabled">\s*<div class="policy-stack">\s*<div class="status-summary"><span class="badge disabled">Disabled by admin/);
});

test('Bot detail has one concise owner availability action and no rename control', () => {
  const html = renderBotDetail({
    session: { ...session, oid: 'owner' },
    bot,
    isOwner: true,
    canDeprovision: true,
    isAdmin: false,
    role: 'owner',
    connection,
  });

  assert.equal((html.match(/<b>Availability<\/b>/g) ?? []).length, 1);
  assert.match(html, /<span class="badge active">Enabled<\/span>/);
  assert.match(html, /Admin override; owner disabled/);
  assert.match(html, /<button type="submit"[^>]*>Enable bot<\/button>/);
  assert.doesNotMatch(html, /<th>Status<\/th>|<th>Lifecycle<\/th>/);
  assert.doesNotMatch(html, /Save name|Maximum 30 characters|\/display-name/);
  assert.doesNotMatch(html, />Disable<\/button>|>Re-enable<\/button>/);
});

test('non-active lifecycle replaces delivery status while transitional', () => {
  const html = renderAdminBots({
    session,
    bots: [{ ...bot, status: 'pending', adminEnabled: null }],
    fleetConnections: { bot: connection },
    list: {
      q: '', sort: 'created', order: 'desc', page: 1, pageSize: 25,
      total: 1, sortOptions: [{ value: 'created', label: 'Created' }],
    },
  });
  assert.match(html, /<span class="badge pending">Provisioning<\/span>/);
  assert.doesNotMatch(html, /<span class="badge active">Enabled<\/span>/);
  assert.doesNotMatch(html, /name="override"/);
  assert.doesNotMatch(html, />active</);
});

test('owner-facing register and detail omit legacy ops copy while keeping admin metadata', () => {
  const reg = renderRegisterForm({
    session, role: 'creator', isAdmin: false, publicBaseUrl: 'https://relay.example.test',
    azureResourceGroup: 'rg-internal-ops', presets: [],
  });
  assert.doesNotMatch(reg, /What gets created|managed identity|rg-internal-ops|Next: review consent|Instance \d/);

  const detail = renderBotDetail({
    session, bot, isOwner: true, isAdmin: false, canDeprovision: true, role: 'creator',
    connection: { ...connection, connected: true, connectedSince: Date.now() },
    azureResourceGroup: 'rg-internal-ops',
  });
  assert.match(detail, /<summary class="btn btn-neutral">Bot info /);
  assert.doesNotMatch(detail, /auto-provisioned|rg-internal-ops|connected to Relay|Instance \d/);
  assert.match(detail, /Connected and ready\./);

  const adminDetail = renderBotDetail({
    session, bot, isOwner: false, isAdmin: true, canDeprovision: true, role: 'admin',
    connection, azureResourceGroup: 'rg-internal-ops',
  });
  assert.match(adminDetail, /auto-provisioned/);
  assert.match(adminDetail, /admin · instance /);
  assert.doesNotMatch(adminDetail, /class="bot-footer"/);

  const listHtml = renderBotsList({
    session, myBots: [bot], myBotsConnections: { bot: { ...connection, connected: true, connectedSince: Date.now() } },
    canCreate: true, isAdmin: false, role: 'creator',
  });
  assert.match(listHtml, /data-bots-view="list"[\s\S]*data-bots-view="cards"/);
  assert.match(listHtml, /class="bot-cards"/);
  assert.doesNotMatch(listHtml, /class="bot-footer"|style="--hue:/);
  assert.match(listHtml, /@keyframes pulse-online/);
});
