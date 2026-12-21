// Copyright (c) Microsoft Corporation.
// Licensed under the MIT License.

// Builds the `twin-config.json` manifest that the local agent reads on
// onboarding. The manifest is embedded INSIDE the teams.zip download
// (alongside manifest.json + icons) so users only ever deal with one zip —
// it serves both purposes (Teams sideload + local-agent import).
//
// Teams sideload tolerates extra files in the manifest zip — it validates
// `manifest.json` against schema and ignores everything else. The agent
// looks up `twin-config.json` by name and ignores everything else. The
// two consumers do not collide.
//
// The manifest is NOT a secret on its own — possession alone gets you
// nothing without an AAD sign-in as the owner OID. The relay's WS gate
// is the real access control. We still gate the download to the owner /
// admins for tidiness.

import type { AppConfig } from '../config.js';
import type { BotRecord } from '../registry/bots-repo.js';
import type { TwinConfigManifest } from '../../../protocol/twin-config.js';
export type { TwinConfigManifest } from '../../../protocol/twin-config.js';

export const TWIN_CONFIG_VERSION = 1;
export const TWIN_CONFIG_FILENAME = 'twin-config.json';
export const TWIN_README_FILENAME = 'README.txt';

export function buildTwinConfigManifest(opts: {
  bot: BotRecord;
  cfg: AppConfig;
  issuedToOid: string;
}): TwinConfigManifest {
  const { bot, cfg, issuedToOid } = opts;
  return {
    version: TWIN_CONFIG_VERSION,
    ownerOid: bot.ownerOid,
    ownerUpn: bot.ownerUpn,
    ownerDisplayName: bot.ownerDisplayName,
    displayName: bot.displayName,
    botAppId: bot.botAppId,
    relayUrl: cfg.publicBaseUrl.replace(/^http/i, 'ws'),
    relayPublicBaseUrl: cfg.publicBaseUrl,
    aadTenantId: cfg.tenantId,
    aadAudience: cfg.appRegClientId,
    aadScope: `api://${cfg.appRegClientId}/${cfg.twinScope}`,
    createdAt: bot.createdAt,
    issuedTo: issuedToOid,
    issuedAt: Date.now(),
  };
}

export function buildTwinReadme(manifest: TwinConfigManifest): string {
  return [
    'TwinX bot package',
    '=================',
    '',
    'This single .zip contains both your Microsoft Teams app package',
    '(`manifest.json` + icons) and your local agent onboarding config',
    '(`twin-config.json`). Use the same .zip for both steps:',
    '',
    '1. Local agent onboarding',
    '   a. Build and start `twin-main` from source (`npm run setup` then',
    '      `node dist/index.js start` inside `twin-main/`).',
    '   b. Open the local TwinX Console at http://127.0.0.1:7321',
    '      (or the port printed on startup).',
    '   c. Import this .zip file in Console so the agent reads `twin-config.json`.',
    '   d. Complete native Microsoft Entra sign-in (Windows WAM or browser',
    '      loopback PKCE — no Azure CLI or Azure subscription is required).',
    `      Expected account: ${manifest.ownerUpn}`,
    '',
    '2. Microsoft Teams app upload',
    '   Upload this same .zip in Microsoft Teams:',
    '   Teams ▸ Apps ▸ Manage your apps ▸ Upload an app ▸ Upload a custom app.',
    '   Teams reads `manifest.json` and the icons and ignores `twin-config.json`.',
    '',
    `Bot: ${manifest.displayName}`,
    `Owner: ${manifest.ownerDisplayName} <${manifest.ownerUpn}>`,
    `Relay: ${manifest.relayUrl}`,
  ].join('\n');
}
