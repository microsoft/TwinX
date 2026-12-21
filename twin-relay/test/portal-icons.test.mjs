// Copyright (c) Microsoft Corporation.
// Licensed under the MIT License.

import assert from 'node:assert/strict';
import test from 'node:test';
import { readFile } from 'node:fs/promises';
import sharp from 'sharp';
import JSZip from 'jszip';

import { renderAdminBots, renderBotsList } from '../dist/portal/pages.js';
import { resolveTeamsIcon } from '../dist/portal/bot-icon.js';
import { buildTeamsZip } from '../dist/portal/teams-zip.js';
import { outlineFromColor, validateTeamsIcon } from '../dist/shared/teams-icon.js';

const session = { oid: 'owner-1', upn: 'owner@example.com', name: 'Owner', exp: 0 };

function bot(botAppId, displayName, iconColor) {
  return {
    ownerOid: 'owner-1',
    ownerUpn: 'owner@example.com',
    ownerDisplayName: 'Owner',
    botAppId,
    uamiName: '',
    uamiResourceId: '',
    azureBotName: '',
    displayName,
    manifestId: '11111111-1111-4111-8111-111111111111',
    iconColor,
    iconOutline: null,
    presetSlug: null,
    status: 'active',
    provisioningMode: 'auto',
    createdAt: 1,
    updatedAt: 1,
  };
}

function assertIconMarkup(html, botAppId, displayName) {
  const base = `/portal/bots/${botAppId}/icon/color`;
  assert.ok(html.includes(`class="bot-icon" src="${base}"`), `${displayName} icon source`);
  assert.ok(html.includes(`alt="Teams app icon for ${displayName}"`), `${displayName} icon alt text`);
  assert.ok(html.includes(`data-fallback-src="${base}?fallback=1"`), `${displayName} broken-image fallback`);
}

test('owner bot list renders custom and fallback Teams icons', () => {
  const custom = bot('custom-icon', 'Custom Twin', Buffer.from('custom color icon'));
  const fallback = bot('fallback-icon', 'Default Twin', null);
  const html = renderBotsList({
    session,
    myBots: [custom, fallback],
    myBotsConnections: {},
    canCreate: true,
    isAdmin: false,
    role: 'creator',
  });

  assertIconMarkup(html, custom.botAppId, custom.displayName);
  assertIconMarkup(html, fallback.botAppId, fallback.displayName);
});

test('admin bot list renders custom and fallback Teams icons', () => {
  const custom = bot('custom-admin-icon', 'Custom Admin Twin', Buffer.from('custom color icon'));
  const fallback = bot('fallback-admin-icon', 'Default Admin Twin', null);
  const html = renderAdminBots({
    session,
    bots: [custom, fallback],
    list: { q: '', sort: 'created', order: 'desc', page: 1, pageSize: 25, total: 2, sortOptions: [{ value: 'created', label: 'Created' }] },
    fleetConnections: {},
  });

  assertIconMarkup(html, custom.botAppId, custom.displayName);
  assertIconMarkup(html, fallback.botAppId, fallback.displayName);
});

test('canonical icon resolver returns uploaded bytes and the existing default', async () => {
  const custom = bot('custom-resolver', 'Custom Resolver', Buffer.from('custom color icon'));
  const fallback = bot('fallback-resolver', 'Fallback Resolver', null);

  const uploaded = await resolveTeamsIcon(custom, 'color');
  assert.equal(uploaded.source, 'row');
  assert.deepEqual(uploaded.bytes, custom.iconColor);

  const defaultIcon = await resolveTeamsIcon(fallback, 'color');
  assert.equal(defaultIcon.source, 'default-fallback');
  assert.deepEqual(defaultIcon.bytes.subarray(0, 4), Buffer.from([0x89, 0x50, 0x4e, 0x47]));
});

test('missing outline uses a visible white favicon mark in the actual ZIP, without overriding custom or preset outlines', async () => {
  const input = bot('11111111-1111-4111-8111-111111111111', 'Default outline', null);
  const fallback = await resolveTeamsIcon(input, 'outline');
  assert.equal(fallback.source, 'default-fallback');
  await validateTeamsIcon(fallback.bytes, 'outline');
  const { data, info } = await sharp(fallback.bytes).ensureAlpha().raw().toBuffer({ resolveWithObject: true });
  assert.equal(info.width, 32);
  assert.equal(info.height, 32);
  let visible = 0;
  for (let i = 0; i < data.length; i += 4) {
    if (data[i + 3]) {
      visible++;
      assert.deepEqual([...data.subarray(i, i + 3)], [255, 255, 255]);
    }
  }
  assert.ok(visible > 50 && visible < 600, `expected favicon glyph rather than blank/tile, got ${visible} pixels`);
  assert.equal(data[3], 0, 'corner is transparent');
  const outlineSvg = await readFile(new URL('../public/default-outline.svg', import.meta.url), 'utf8');
  const color = await sharp(Buffer.from(outlineSvg)).resize(192, 192).png().toBuffer();
  assert.deepEqual(fallback.bytes, await outlineFromColor(color), 'default matches the canonical outline glyph');
  const { buffer } = await buildTeamsZip({
    bot: input, botHostname: 'relay.example',
    cfg: { tenantId: 'tenant', appRegClientId: 'app', twinScope: 'twin.connect', publicBaseUrl: 'https://relay.example' },
    issuedToOid: input.ownerOid,
  });
  const zip = await JSZip.loadAsync(buffer);
  assert.deepEqual(await zip.file('outline.png').async('nodebuffer'), fallback.bytes);
  const uploaded = Buffer.from('user-supplied outline');
  assert.deepEqual((await resolveTeamsIcon({ ...input, iconOutline: uploaded }, 'outline')).bytes, uploaded);
  const preset = await resolveTeamsIcon({ ...input, presetSlug: 'high-voltage' }, 'outline');
  assert.equal(preset.source, 'preset');
  assert.deepEqual(preset.bytes, await readFile(new URL('../public/preset-icons/high-voltage/outline-32.png', import.meta.url)));
});
