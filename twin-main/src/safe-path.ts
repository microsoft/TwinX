// Copyright (c) Microsoft Corporation.
// Licensed under the MIT License.

import { isAbsolute, relative, resolve, sep } from 'node:path';

const WINDOWS_DRIVE_ROOTS = Array.from({ length: 26 }, (_, i) => `${String.fromCharCode(65 + i)}:\\`);

/** Resolve `childPath` strictly inside `baseDir`, rejecting traversal outside `baseDir` and null bytes. */
export function resolveSafeChild(baseDir: string, childPath: string): string | null {
  if (typeof childPath !== 'string' || !childPath || childPath.includes('\0')) return null;
  const root = resolve(baseDir);
  const rootPrefix = root.endsWith(sep) ? root : `${root}${sep}`;
  const rel = relative(root, resolve(root, childPath));
  if (!rel || rel.startsWith('..') || isAbsolute(rel)) return null;
  const target = resolve(root, rel);
  if (!target.startsWith(rootPrefix)) return null;
  return target;
}

/** Validate and normalize an intentional local filesystem path, rejecting null bytes and UNC network paths. */
export function resolveLocalPath(rawPath: string): string | null {
  if (typeof rawPath !== 'string') return null;
  const trimmed = rawPath.trim();
  if (!trimmed || trimmed.includes('\0')) return null;
  // Reject Windows UNC shares (\\server\share or //server/share) to prevent SMB/NTLM leaks.
  if (trimmed.startsWith('\\\\') || trimmed.startsWith('//')) return null;
  const normalized = resolve(trimmed);
  if (process.platform === 'win32') {
    const drive = WINDOWS_DRIVE_ROOTS.find((root) => normalized.toUpperCase().startsWith(root));
    if (!drive) return null;
    const rel = relative(drive, normalized);
    if (rel.startsWith('..') || isAbsolute(rel)) return null;
    const target = resolve(drive, rel);
    if (target !== drive && !target.startsWith(drive)) return null;
    return target;
  }
  const posixRoot = '/';
  if (!normalized.startsWith(posixRoot)) return null;
  const rel = relative(posixRoot, normalized);
  if (rel.startsWith('..') || isAbsolute(rel)) return null;
  const target = resolve(posixRoot, rel);
  if (target !== posixRoot && !target.startsWith(posixRoot)) return null;
  return target;
}
