// Copyright (c) Microsoft Corporation.
// Licensed under the MIT License.

// Downloads inbound Teams image attachments to local files using a
// short-lived connector token the relay handed us (issue #54).
//
// Why here and not the relay: shipping multi-MB image bytes over the WS is
// wasteful. The relay holds the bot identity (so only it can mint the token);
// it mints one and we — the laptop — do the actual GET. We then write each
// image to a local file under data/inbound-media/ and hand the Copilot SDK a
// `file` attachment (a local absolute path). The `file` attachment is the
// stable, non-experimental SDK path; the CLI sniffs the file's mime and routes
// images to the vision model, so the agent can actually SEE what the user sent.
// Downloaded files are kept on disk (no automatic cleanup).
//
// Everything here is best-effort: a download failure must never break the turn.
// We simply surface fewer (or no) images; the agent still gets the text + the
// attachment summary.

import { mkdir, writeFile } from 'node:fs/promises';
import { join } from 'node:path';

import { REPO_DATA_DIR } from './config.js';
import { getLogger } from './log.js';

const flog = getLogger('teams-attachments');

/** Hard cap on a single image we will pull into the model context. Teams inline
 *  images are usually well under this; anything larger is skipped (the agent
 *  still sees the attachment summary). */
const MAX_IMAGE_BYTES = 5 * 1024 * 1024;

/** Total budget across all images in one message. */
const MAX_TOTAL_BYTES = 8 * 1024 * 1024;

const MEDIA_DIR = join(REPO_DATA_DIR, 'inbound-media');

/**
 * HTTPS hosts we will attach the bot connector token to. The token is a bot-wide
 * Bot Framework credential, so we must only ever send it to genuine Teams /
 * Bot Framework attachment endpoints — never to an arbitrary host that happened
 * to appear in a `contentUrl`. Inbound activities are JWT-verified by the relay,
 * so in the normal path contentUrl is Teams-supplied; this is defense-in-depth
 * against any path that could inject an attacker-controlled URL (token exfil).
 *
 * `*.trafficmanager.net` is the PUBLIC Azure Traffic Manager namespace — any
 * customer can provision a subdomain there — so we match ONLY the exact Teams
 * connector host `smba.trafficmanager.net`, never the suffix, to keep the
 * token-bearing GET (`Authorization: Bearer <bot token>` in `downloadOne`) off
 * an attacker-controlled host (token exfil, #54). `.botframework.com` and
 * `.botapi.skype.com` subdomains are Microsoft-provisioned (not customer-
 * provisionable), so suffix matching is safe there; the Teams channel AMS host
 * that delivers channel-message images is `pilot1.botapi.skype.com`.
 */
export function isAllowedAttachmentHost(rawUrl: string): boolean {
  let host: string;
  try {
    const url = new URL(rawUrl);
    if (url.protocol !== 'https:') return false;
    host = url.hostname.toLowerCase();
  } catch {
    return false;
  }
  return (
    host === 'smba.trafficmanager.net' ||
    host === 'api.botframework.com' ||
    host.endsWith('.botframework.com') ||
    host.endsWith('.botapi.skype.com')
  );
}

export interface InboundImage {
  /** Absolute path to the downloaded image on local disk. */
  path: string;
  /** MIME type from the download response (e.g. image/png). */
  mimeType: string;
  /** Display name shown to the model. */
  name?: string;
}

interface RawAttachment {
  contentType?: string;
  contentUrl?: string;
  name?: string;
}

/**
 * Download every image attachment on the activity to a local temp file. Returns
 * [] when there's no token, no image attachments, or all downloads fail. Never
 * throws.
 */
export async function downloadInboundImages(
  activity: { attachments?: unknown; conversation?: { id?: string } },
  token: string | undefined,
): Promise<InboundImage[]> {
  if (!token) return [];
  const atts = Array.isArray(activity.attachments) ? (activity.attachments as RawAttachment[]) : [];
  const images = atts.filter(
    (a) =>
      typeof a?.contentType === 'string' &&
      a.contentType.toLowerCase().startsWith('image/') &&
      typeof a.contentUrl === 'string' &&
      /^https?:\/\//i.test(a.contentUrl),
  );
  if (images.length === 0) return [];

  // Defense-in-depth: only attach the bot connector token to genuine Teams /
  // Bot Framework hosts. A non-allowlisted host is dropped (the agent still
  // sees the attachment summary) rather than leaking the token. (#54)
  const allowed = images.filter((a) => isAllowedAttachmentHost(a.contentUrl!));
  if (allowed.length < images.length) {
    flog.warn('skipped non-allowlisted attachment URL(s)', {
      skipped: images.length - allowed.length,
      hosts: Array.from(
        new Set(
          images
            .filter((a) => !isAllowedAttachmentHost(a.contentUrl!))
            .map((a) => {
              try {
                return new URL(a.contentUrl!).hostname;
              } catch {
                return '?';
              }
            }),
        ),
      ).slice(0, 4),
    });
  }
  if (allowed.length === 0) return [];

  try {
    await mkdir(MEDIA_DIR, { recursive: true });
  } catch (err) {
    flog.warn('mkdir media dir failed', { err: (err as Error).message });
    return [];
  }

  const out: InboundImage[] = [];
  let total = 0;
  for (const att of allowed) {
    try {
      const got = await downloadOne(att.contentUrl!, token, att.name, total);
      if (!got) continue;
      total = got.runningTotal;
      out.push(got.image);
    } catch (err) {
      flog.warn('image download threw', { err: (err as Error).message });
    }
  }
  if (out.length > 0) {
    flog.info('downloaded inbound images', { count: out.length, totalBytes: total });
  }
  return out;
}

async function downloadOne(
  url: string,
  token: string,
  name: string | undefined,
  runningTotal: number,
): Promise<{ image: InboundImage; runningTotal: number } | undefined> {
  const res = await fetch(url, { headers: { Authorization: `Bearer ${token}` } });
  if (!res.ok) {
    flog.warn('image download non-ok', { status: res.status });
    return undefined;
  }
  const declared = res.headers.get('content-length');
  if (declared && Number(declared) > MAX_IMAGE_BYTES) {
    flog.warn('image too large — skipping', { bytes: Number(declared) });
    return undefined;
  }
  const buf = Buffer.from(await res.arrayBuffer());
  if (buf.byteLength > MAX_IMAGE_BYTES) {
    flog.warn('image too large after fetch — skipping', { bytes: buf.byteLength });
    return undefined;
  }
  if (runningTotal + buf.byteLength > MAX_TOTAL_BYTES) {
    flog.warn('image budget exceeded — skipping remainder', { total: runningTotal });
    return undefined;
  }
  const mimeType = normalizeMime(res.headers.get('content-type'), buf);
  const ext = extForMime(mimeType);
  const fileName = `img-${Date.now()}-${Math.random().toString(36).slice(2, 8)}.${ext}`;
  const path = join(MEDIA_DIR, fileName);
  await writeFile(path, buf);
  return {
    image: { path, mimeType, name: name ?? fileName },
    runningTotal: runningTotal + buf.byteLength,
  };
}

function normalizeMime(headerValue: string | null, buf: Buffer): string {
  const fromHeader = headerValue?.split(';')[0]?.trim().toLowerCase();
  if (fromHeader && fromHeader.startsWith('image/')) return fromHeader;
  // Sniff common magic bytes when the connector returns a generic type.
  if (buf.length >= 4) {
    if (buf[0] === 0x89 && buf[1] === 0x50) return 'image/png';
    if (buf[0] === 0xff && buf[1] === 0xd8) return 'image/jpeg';
    if (buf[0] === 0x47 && buf[1] === 0x49) return 'image/gif';
    if (buf[0] === 0x52 && buf[1] === 0x49) return 'image/webp';
  }
  return 'image/png';
}

function extForMime(mime: string): string {
  switch (mime) {
    case 'image/png':
      return 'png';
    case 'image/jpeg':
      return 'jpg';
    case 'image/gif':
      return 'gif';
    case 'image/webp':
      return 'webp';
    default:
      return 'png';
  }
}
