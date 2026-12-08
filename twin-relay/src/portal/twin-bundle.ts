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
    'Twin bot package',
    '================',
    '',
    'This zip does double duty:',
    '',
    '1. Teams sideload — Teams ▸ Apps ▸ Manage your apps ▸ Upload an app',
    '   Teams reads `manifest.json` + the two icons and ignores the rest.',
    '',
    '2. Local agent onboarding',
    '   a. Make sure `az login` is current as the bundle owner.',
    `      Expected account: ${manifest.ownerUpn}`,
    '   b. Start twin-main:',
    '      `node dist/index.js start --port 7331 --data ./data/twin-7331`',
    '   c. Open http://127.0.0.1:7331/ in your browser.',
    '   d. Drop this zip file onto the page. The agent reads',
    '      `twin-config.json`, gets a token from your local `az login`,',
    '      and connects to the relay automatically — no in-app sign-in.',
    '',
    `Bot: ${manifest.displayName}`,
    `Owner: ${manifest.ownerDisplayName} <${manifest.ownerUpn}>`,
    `Relay: ${manifest.relayUrl}`,
  ].join('\n');
}
