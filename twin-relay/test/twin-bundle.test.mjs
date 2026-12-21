// Copyright (c) Microsoft Corporation.
// Licensed under the MIT License.

import assert from 'node:assert/strict';
import test from 'node:test';
import JSZip from 'jszip';

import { buildTwinConfigManifest, buildTwinReadme, TWIN_CONFIG_FILENAME, TWIN_README_FILENAME } from '../dist/portal/twin-bundle.js';
import { buildTeamsZip } from '../dist/portal/teams-zip.js';

const bot = {
  ownerOid: '00000000-0000-4000-8000-000000000123',
  ownerUpn: 'owner@contoso.example',
  ownerDisplayName: 'Contoso Owner',
  botAppId: '00000000-0000-4000-8000-000000000456',
  uamiName: 'uami-owner',
  uamiResourceId: '/subscriptions/sub/resourceGroups/rg/providers/Microsoft.ManagedIdentity/userAssignedIdentities/uami-owner',
  azureBotName: 'bot-owner',
  displayName: 'Owner TwinX',
  manifestId: '00000000-0000-4000-8000-000000000789',
  iconColor: null,
  iconOutline: null,
  presetSlug: null,
  status: 'active',
  provisioningMode: 'auto',
  adminEnabled: null,
  revision: 'r1',
  createdAt: 1700000000000,
  updatedAt: 1700000000000,
};

const cfg = {
  tenantId: '00000000-0000-4000-8000-000000000999',
  appRegClientId: '00000000-0000-4000-8000-000000000aaa',
  twinScope: 'twin.connect',
  publicBaseUrl: 'https://contoso-twinx.azurewebsites.net',
};

test('buildTwinReadme documents single-zip native MSAL onboarding without az login', () => {
  const manifest = buildTwinConfigManifest({ bot, cfg, issuedToOid: bot.ownerOid });
  const readme = buildTwinReadme(manifest);

  assert.match(readme, /manifest\.json/);
  assert.match(readme, /twin-config\.json/);
  assert.match(readme, /http:\/\/127\.0\.0\.1:7321/);
  assert.match(readme, /Microsoft Entra sign-in/);
  assert.match(readme, /Windows WAM or browser\s+loopback PKCE/);
  assert.match(readme, /no Azure CLI or Azure subscription is required/i);
  assert.match(readme, /Upload a custom app/);
  assert.match(readme, /Expected account: owner@contoso\.example/);
  assert.match(readme, /Bot: Owner TwinX/);
  assert.match(readme, /Relay: wss:\/\/contoso-twinx\.azurewebsites\.net/);

  assert.doesNotMatch(readme, /az login/i);
  assert.doesNotMatch(readme, /no in-app sign-in/i);
  assert.doesNotMatch(readme, /7331/);
});

test('buildTeamsZip embeds updated README.txt alongside manifest.json and twin-config.json', async () => {
  const { buffer } = await buildTeamsZip({
    bot,
    botHostname: 'contoso-twinx.azurewebsites.net',
    cfg,
    issuedToOid: bot.ownerOid,
  });

  const zip = await JSZip.loadAsync(buffer);
  assert.ok(zip.file('manifest.json'));
  assert.ok(zip.file('color.png'));
  assert.ok(zip.file('outline.png'));
  assert.ok(zip.file(TWIN_CONFIG_FILENAME));
  const readmeFile = zip.file(TWIN_README_FILENAME);
  assert.ok(readmeFile);

  const readme = await readmeFile.async('string');
  assert.match(readme, /http:\/\/127\.0\.0\.1:7321/);
  assert.match(readme, /Windows WAM/);
  assert.doesNotMatch(readme, /az login/i);
});
