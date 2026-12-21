// Copyright (c) Microsoft Corporation.
// Licensed under the MIT License.

// Outbound image support — shared between the real Teams send path
// (orchestrator.buildActivity) and the test-chat simulator (test-chats/registry).
//
// The LLM hands Twin ONLY a local file path OR a public http(s) URL (see
// agents/parts/response-format.md). Twin resolves it into a Teams image
// attachment: local files are inlined as base64 data URIs (Teams caps inline
// images ~1 MB); URLs are passed through for Teams to fetch. An image is always
// sent as its OWN message with NO top-level text — a Teams activity carrying
// both text and attachments loses its messageId.

import { readFileSync, statSync } from 'node:fs';
import { getLogger } from '../log.js';
import { resolveLocalPath } from '../safe-path.js';

const log = getLogger('image-attachment');

/** A resolved image source: a local file `path` OR a public http(s) `url`
 *  (exactly one), plus optional alt text. This is the shape the markdown image
 *  extractor (`markdown-images.ts`) and the Teams attachment builder share. */
export interface ImageSource {
  path?: string;
  url?: string;
  altText?: string;
}

export const MAX_IMAGE_INLINE_BYTES = 1024 * 1024;

/** Keep filesystem paths out of public image errors; retain raw diagnostics in the cause. */
export function toPublicLocalImageError(err: unknown, _localPath?: string): string {
  const code = typeof err === 'object' && err !== null && 'code' in err
    ? String((err as { code?: unknown }).code ?? '')
    : '';
  if (code === 'ENOENT' || code === 'ENOTDIR') return 'file not found';
  if (code === 'EISDIR') return 'path is a directory';
  if (code === 'EACCES' || code === 'EPERM') return 'permission denied';
  const message = err instanceof Error ? err.message : String(err);
  // Only our path-free messages are public. Unknown filesystem diagnostics may
  // escape/control-encode filenames, so matching literal paths cannot sanitize them.
  if (message === 'file not found' || message === 'permission denied'
      || message === 'path is a directory' || message === 'path is not a regular file') return message;
  if (/^file too large \(\d+ bytes, max \d+\)$/.test(message)) return message;
  return 'local file could not be read';
}

export function mimeForImagePath(p: string): string {
  const ext = p.toLowerCase().split(/[?#]/)[0]!.split('.').pop() ?? '';
  switch (ext) {
    case 'jpg':
    case 'jpeg': return 'image/jpeg';
    case 'gif': return 'image/gif';
    case 'webp': return 'image/webp';
    case 'bmp': return 'image/bmp';
    case 'png':
    default: return 'image/png';
  }
}

export function resolveImageSource(image: ImageSource): { contentType: string; contentUrl: string } {
  if (image.url) {
    if (!/^https?:\/\//i.test(image.url)) throw new Error('url must be http(s)');
    return { contentType: mimeForImagePath(image.url), contentUrl: image.url };
  }
  if (image.path) {
    const safePath = resolveLocalPath(image.path);
    if (!safePath) throw new Error('invalid local image path');
    let buf: Buffer;
    try {
      const st = statSync(safePath);
      if (st.isDirectory()) throw new Error('path is a directory');
      if (!st.isFile()) throw new Error('path is not a regular file');
      if (st.size > MAX_IMAGE_INLINE_BYTES) {
        throw new Error(`file too large (${st.size} bytes, max ${MAX_IMAGE_INLINE_BYTES})`);
      }
      buf = readFileSync(safePath);
    } catch (err) {
      throw new Error(toPublicLocalImageError(err, safePath), { cause: err });
    }
    if (buf.byteLength > MAX_IMAGE_INLINE_BYTES) {
      throw new Error(`file too large (${buf.byteLength} bytes, max ${MAX_IMAGE_INLINE_BYTES})`);
    }
    const contentType = mimeForImagePath(safePath);
    return { contentType, contentUrl: `data:${contentType};base64,${buf.toString('base64')}` };
  }
  throw new Error('image has neither path nor url');
}

/** Build a Teams message activity carrying a single image attachment and no
 *  top-level text. Throws if the source can't be resolved. */
export function buildImageAttachmentActivity(image: ImageSource): Record<string, unknown> {
  const { contentType, contentUrl } = resolveImageSource(image);
  if (contentType === 'image/gif') {
    log.info('inline GIF attachment built; Teams renders animated GIFs statically', {
      source: image.url ? 'url' : 'local',
      contentType,
    });
  }
  const attachment: Record<string, unknown> = { contentType, contentUrl };
  if (image.altText?.trim()) attachment.name = image.altText.trim();
  return { type: 'message', attachments: [attachment] };
}
