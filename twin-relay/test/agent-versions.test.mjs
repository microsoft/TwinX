// Copyright (c) Microsoft Corporation.
// Licensed under the MIT License.

import test from 'node:test';
import assert from 'node:assert/strict';
import { classifyAgentVersion, compareAgentVersions } from '../dist/agent-versions.js';
import { resolveAgentDistributionUrl } from '../dist/config.js';
import { renderAdminBots, renderBotDetail, renderBotsList, renderRegisterForm } from '../dist/portal/pages.js';

test('agent distribution is local by default and only follows an explicit TWIN_AGENT_DISTRIBUTION_URL', () => {
  const shared = 'https://releases.example.test';
  for (const env of [
    {},
    { TWIN_ENVIRONMENT: 'prod', TWIN_INSTANCE_ID: '1' },
    { TWIN_ENVIRONMENT: 'test', TWIN_INSTANCE_ID: '0' },
    { TWIN_ENVIRONMENT: 'test', TWIN_INSTANCE_ID: '1' },
    { TWIN_ENVIRONMENT: 'test', TWIN_INSTANCE_ID: '2' },
    { TWIN_ENVIRONMENT: 'test', TWIN_INSTANCE_ID: '1', TWIN_AGENT_DISTRIBUTION_URL: 'local' },
  ]) {
    assert.equal(resolveAgentDistributionUrl(env), undefined);
  }
  assert.equal(resolveAgentDistributionUrl({ TWIN_AGENT_DISTRIBUTION_URL: ' https://releases.example.test/ ' }),
    shared);
  for (const source of ['not a URL', 'http://releases.example.test', 'https://user:password@releases.example.test',
    'https://releases.example.test/agent', 'https://releases.example.test/?token=secret', 'https://releases.example.test/#fragment']) {
    assert.throws(() => resolveAgentDistributionUrl({ TWIN_AGENT_DISTRIBUTION_URL: source }), /TWIN_AGENT_DISTRIBUTION_URL/);
  }
  assert.throws(() => resolveAgentDistributionUrl({
    TWIN_AGENT_DISTRIBUTION_URL: shared, TWIN_PUBLIC_BASE_URL: `${shared}/`,
  }), /TWIN_AGENT_DISTRIBUTION_URL/);
});

test('portal setup and register pages use deployment publicBaseUrl', () => {
  const prev = process.env.TWIN_PUBLIC_BASE_URL;
  delete process.env.TWIN_PUBLIC_BASE_URL;
  try {
    const session = { oid: 'owner-1', upn: 'owner@contoso.example', name: 'Owner', exp: 9999999999, csrfToken: 'csrf' };
    const bot = {
      botAppId: '11111111-1111-1111-1111-111111111111',
      displayName: 'Contoso Twin',
      ownerOid: 'owner-1',
      ownerUpn: 'owner@contoso.example',
      ownerDisplayName: 'Owner',
      status: 'active',
      createdAt: 1,
      revision: 'rev-1',
    };
    const detail = renderBotDetail({
      session, bot, isOwner: true, canDeprovision: true, isAdmin: false, role: 'creator',
      connection: null, publicBaseUrl: 'https://twin.contoso.example/',
    });
    assert.match(detail, /https:\/\/twin\.contoso\.example/);
    assert.match(detail, /node dist\/index\.js start/);
    assert.doesNotMatch(detail, /\/install\.ps1|\/install\.sh/);

    const fallbackDetail = renderBotDetail({
      session, bot, isOwner: true, canDeprovision: true, isAdmin: false, role: 'creator', connection: null,
    });
    assert.ok(fallbackDetail.includes('Contoso Twin'));

    const reg = renderRegisterForm({
      session, role: 'creator', publicBaseUrl: 'https://twin.contoso.example', azureResourceGroup: 'rg-contoso-twin', presets: [],
    });
    assert.doesNotMatch(reg, /rg-contoso-twin/);

    const adminDetail = renderBotDetail({
      session, bot, isOwner: false, canDeprovision: true, isAdmin: true, role: 'admin',
      connection: null, azureResourceGroup: 'rg-contoso-twin',
    });
    assert.match(adminDetail, /rg-contoso-twin/);
  } finally {
    if (prev !== undefined) process.env.TWIN_PUBLIC_BASE_URL = prev;
  }
});

test('portal version classification never prompts Preview bots to downgrade to older Stable', () => {
  assert.equal(compareAgentVersions('0.8.15', '0.8.5'), 1);
  assert.equal(classifyAgentVersion('0.8.15', '0.8.5', '0.8.27').kind, 'preview_outdated');
  assert.equal(classifyAgentVersion('0.8.27', '0.8.5', '0.8.27').kind, 'preview_current');
  assert.equal(classifyAgentVersion('0.8.27', '0.8.27', '0.8.27').kind, 'up_to_date');
  assert.equal(classifyAgentVersion('0.8.4', '0.8.5', '0.8.27').kind, 'update_available');

  const session = { oid: 'owner-1', upn: 'owner@contoso.example', name: 'Owner', exp: 9999999999, csrfToken: 'csrf' };
  const bot = {
    botAppId: '11111111-1111-1111-1111-111111111111',
    displayName: 'Preview Bot',
    ownerOid: 'owner-1',
    ownerUpn: 'owner@contoso.example',
    ownerDisplayName: 'Owner',
    status: 'active',
    createdAt: 1,
    revision: 'rev-1',
  };
  const conn = { connected: true, connectedSince: Date.now() - 1000, ownerUpn: 'owner@contoso.example', agentVersion: '0.8.15', caps: ['update'], lastSeenAt: Date.now() };

  const ownerList = renderBotsList({
    session, myBots: [bot], myBotsConnections: { [bot.botAppId]: conn },
    canCreate: true, isAdmin: false, role: 'creator',
    latestAgentVersion: '0.8.5', latestPreviewVersion: '0.8.27',
  });
  assert.ok(ownerList.includes('class="badge preview"'));
  assert.ok(ownerList.includes('v0.8.27 in Console'));
  assert.ok(!ownerList.includes('aria-label="Update to v0.8.5"'));
  assert.ok(!ownerList.includes('data-current="'));

  const detail = renderBotDetail({
    session, bot, isOwner: true, canDeprovision: true, isAdmin: false, role: 'creator',
    connection: conn, latestAgentVersion: '0.8.5', latestPreviewVersion: '0.8.27',
  });
  assert.ok(detail.includes('class="badge preview"'));
  assert.ok(!detail.includes('Update available — '));

  const adminList = renderAdminBots({
    session, bots: [bot], fleetConnections: { [bot.botAppId]: conn },
    list: { q: '', sort: 'created', order: 'desc', page: 1, pageSize: 25, total: 1, sortOptions: [{ value: 'created', label: 'Created' }] },
    latestAgentVersion: '0.8.5', latestPreviewVersion: '0.8.27',
  });
  assert.ok(adminList.includes('class="badge preview"'));
  assert.ok(!adminList.includes('v0.8.15 ⬆'));
});
