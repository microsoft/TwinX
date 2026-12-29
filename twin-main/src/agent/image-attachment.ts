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

import { readFileSync, realpathSync, statSync } from 'node:fs';
import { extname, isAbsolute, relative, resolve, sep } from 'node:path';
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

export interface ResolveImageOptions {
  /** Optional allowlist of canonical root directories that local image paths must reside within. */
  allowedRoots?: readonly string[];
}

export const MAX_IMAGE_INLINE_BYTES = 1024 * 1024;

export const ALLOWED_LOCAL_IMAGE_EXTENSIONS = new Set([
  '.png',
  '.jpg',
  '.jpeg',
  '.gif',
  '.webp',
  '.bmp',
]);

function isAllowedLocalImagePath(filePath: string): boolean {
  return ALLOWED_LOCAL_IMAGE_EXTENSIONS.has(extname(filePath).toLowerCase());
}

function isPathInsideRoot(rootDir: string, targetPath: string): boolean {
  const root = resolve(rootDir);
  const target = resolve(targetPath);
  const rootPrefix = root.endsWith(sep) ? root : `${root}${sep}`;
  const rel = relative(root, target);
  if (!rel || rel === '..' || rel.startsWith(`..${sep}`) || isAbsolute(rel)) return false;
  return process.platform === 'win32'
    ? target.toLowerCase().startsWith(rootPrefix.toLowerCase())
    : target.startsWith(rootPrefix);
}

function isInsideAnyAllowedRoot(targetPath: string, allowedRoots: readonly string[], canonicalizeRoots: boolean): boolean {
  for (const rawRoot of allowedRoots) {
    if (typeof rawRoot !== 'string' || !rawRoot.trim()) continue;
    const rawResolved = resolve(rawRoot);
    if (!canonicalizeRoots && isPathInsideRoot(rawResolved, targetPath)) return true;
    let canonicalRoot = rawResolved;
    try { canonicalRoot = realpathSync(rawResolved); } catch { /* use resolved root */ }
    if (isPathInsideRoot(canonicalRoot, targetPath)) return true;
  }
  return false;
}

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
      || message === 'path is a directory' || message === 'path is not a regular file'
      || message === 'unsupported image file type' || message === 'path outside allowed directory') return message;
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

export function resolveImageSource(image: ImageSource, options?: ResolveImageOptions): { contentType: string; contentUrl: string } {
  if (image.url) {
    if (!/^https?:\/\//i.test(image.url)) throw new Error('url must be http(s)');
    return { contentType: mimeForImagePath(image.url), contentUrl: image.url };
  }
  if (image.path) {
    if (image.path.includes('\0')) {
      throw new Error('local file could not be read', {
        cause: Object.assign(new TypeError('The path must be a string without null bytes'), { code: 'ERR_INVALID_ARG_VALUE' }),
      });
    }
    if (process.platform === 'win32' && /^\\\\\.\\/.test(image.path.trim())) {
      throw new Error('path is not a regular file');
    }
    const safePath = resolveLocalPath(image.path);
    if (!safePath) throw new Error('local file could not be read');
    const allowedRoots = options?.allowedRoots;
    if (allowedRoots && !isInsideAnyAllowedRoot(safePath, allowedRoots, false)) {
      throw new Error('path outside allowed directory');
    }
    let buf: Buffer;
    let canonicalPath: string;
    try {
      canonicalPath = realpathSync(safePath);
      if (allowedRoots && !isInsideAnyAllowedRoot(canonicalPath, allowedRoots, true)) {
        throw new Error('path outside allowed directory');
      }
      const st = statSync(canonicalPath);
      if (st.isDirectory()) throw new Error('path is a directory');
      if (!st.isFile()) throw new Error('path is not a regular file');
      if (!isAllowedLocalImagePath(safePath) || !isAllowedLocalImagePath(canonicalPath)) {
        throw new Error('unsupported image file type');
      }
      if (st.size > MAX_IMAGE_INLINE_BYTES) {
        throw new Error(`file too large (${st.size} bytes, max ${MAX_IMAGE_INLINE_BYTES})`);
      }
      buf = readFileSync(canonicalPath);
    } catch (err) {
      throw new Error(toPublicLocalImageError(err, safePath), { cause: err });
    }
    if (buf.byteLength > MAX_IMAGE_INLINE_BYTES) {
      throw new Error(`file too large (${buf.byteLength} bytes, max ${MAX_IMAGE_INLINE_BYTES})`);
    }
    const contentType = mimeForImagePath(canonicalPath);
    return { contentType, contentUrl: `data:${contentType};base64,${buf.toString('base64')}` };
  }
  throw new Error('image has neither path nor url');
}

/** Build a Teams message activity carrying a single image attachment and no
 *  top-level text. Throws if the source can't be resolved. */
export function buildImageAttachmentActivity(image: ImageSource, options?: ResolveImageOptions): Record<string, unknown> {
  const { contentType, contentUrl } = resolveImageSource(image, options);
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
