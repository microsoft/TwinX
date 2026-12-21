// Copyright (c) Microsoft Corporation.
// Licensed under the MIT License.

// Teams app package builder — also the local agent bundle.
//
// Renders a manifest template + bundles color.png/outline.png into a zip
// ready for sideload via Teams ▸ Apps ▸ Upload a custom app. We ALSO
// embed `twin-config.json` and a README so the same zip can be dropped
// onto the local twin-main's /onboard page — Teams ignores the
// extra files, the agent ignores the Teams-only files. One download,
// two purposes, no duplication.
//
// Icon source resolution order (per icon):
//   1. bot.presetSlug set → twin-relay/public/preset-icons/<slug>/color-192.png
//      (or outline-32.png). Preset bytes never live in the registry row.
//   2. bot.iconColor / iconOutline buffer → user-uploaded bytes from registry.
//   3. fallback to twin-relay/public/default-color.png / default-outline.png.

import JSZip from 'jszip';

import type { AppConfig } from '../config.js';
import type { BotRecord } from '../registry/bots-repo.js';
import { log } from '../shared/log.js';
import {
  buildTwinConfigManifest,
  buildTwinReadme,
  TWIN_CONFIG_FILENAME,
  TWIN_README_FILENAME,
} from './twin-bundle.js';
import { resolveTeamsIcon } from './bot-icon.js';
import { normalizeZipFilename } from './zip-filename.js';
import { defaultTeamsManifestTemplate, renderTeamsManifest } from './teams-manifest-template.js';

export interface BuildZipInput {
  bot: BotRecord;
  /** Hostname (no scheme) of the bot service, e.g. my-twin-relay.azurewebsites.net */
  botHostname: string;
  cfg: AppConfig;
  /** AAD OID of the user who triggered the download — recorded in twin-config.json. */
  issuedToOid: string;
  teamsManifestTemplate?: string;
}

export function bumpManifestVersion(baseVersion: string, revision = 0): string {
  const match = /^(\d+)\.(\d+)\.(\d+)$/.exec(baseVersion);
  if (!match) throw new Error(`Invalid Teams manifest version: ${baseVersion}`);
  const offset = Number.isInteger(revision) && revision > 0 ? revision : 0;
  return `${match[1]}.${match[2]}.${Number(match[3]) + offset}`;
}

export function resolveBotTeamsAppVersion(
  teamsManifestTemplate: string | undefined,
  manifestRevision = 0,
): string | undefined {
  try {
    const parsed = JSON.parse(teamsManifestTemplate ?? defaultTeamsManifestTemplate()) as { version?: unknown };
    if (typeof parsed.version !== 'string') return undefined;
    return bumpManifestVersion(parsed.version, manifestRevision);
  } catch {
    return undefined;
  }
}

export async function buildTeamsZip(input: BuildZipInput): Promise<{ buffer: Buffer; filename: string; appVersion: string }> {
  const { bot, botHostname, cfg, issuedToOid } = input;
  const upnLocal = bot.ownerUpn.split('@')[0].toLowerCase().replace(/[^a-z0-9-]/g, '-');

  const manifest = renderTeamsManifest(input.teamsManifestTemplate ?? defaultTeamsManifestTemplate(), {
    manifestId: bot.manifestId,
    botId: bot.botAppId,
    ownerName: bot.ownerDisplayName,
    ownerUpnLocal: upnLocal,
    displayName: bot.displayName,
    displayNameShort: bot.displayName.slice(0, 30),
    botHostname,
  });
  manifest.version = bumpManifestVersion(String(manifest.version), bot.manifestRevision ?? 0);

  const [colorPick, outlinePick] = await Promise.all([
    resolveTeamsIcon(bot, 'color'),
    resolveTeamsIcon(bot, 'outline'),
  ]);
  log.info('[teams-zip] icon resolution', {
    botAppId: bot.botAppId,
    presetSlug: bot.presetSlug ?? null,
    color: { source: colorPick.source, bytes: colorPick.bytes.length },
    outline: { source: outlinePick.source, bytes: outlinePick.bytes.length },
  });

  const twinConfig = buildTwinConfigManifest({ bot, cfg, issuedToOid });
  const readme = buildTwinReadme(twinConfig);

  const zip = new JSZip();
  zip.file('manifest.json', JSON.stringify(manifest, null, 2));
  zip.file('color.png', colorPick.bytes);
  zip.file('outline.png', outlinePick.bytes);
  // Local-agent bits — Teams sideload silently ignores these.
  zip.file(TWIN_CONFIG_FILENAME, JSON.stringify(twinConfig, null, 2));
  zip.file(TWIN_README_FILENAME, readme);

  const buffer = await zip.generateAsync({
    type: 'nodebuffer',
    compression: 'DEFLATE',
    compressionOptions: { level: 6 },
  });

  const appVersion = String(manifest.version);
  const filename = normalizeZipFilename(bot.displayName, appVersion);
  return { buffer, filename, appVersion };
}
