// Copyright (c) Microsoft Corporation.
// Licensed under the MIT License.

import { load } from 'koffi';
import { join, parse, toNamespacedPath } from 'node:path';
import { pidLiveness } from './sdk-session-locks.js';

// Node opens files with FILE_SHARE_DELETE and unlink operates by name. Neither
// can protect a new CLI's replacement marker between the PID check and delete.
const kernel = load('kernel32.dll');
const driveType = kernel.func('uint32_t __stdcall GetDriveTypeW(str16)');
const longPath = kernel.func('uint32_t __stdcall GetLongPathNameW(str16, void *, uint32_t)');
const open = kernel.func('intptr_t __stdcall CreateFileW(str16, uint32_t, uint32_t, void *, uint32_t, uint32_t, void *)');
const finalPath = kernel.func('uint32_t __stdcall GetFinalPathNameByHandleW(intptr_t, void *, uint32_t, uint32_t)');
const fileInfo = kernel.func('int __stdcall GetFileInformationByHandle(intptr_t, void *)');
const read = kernel.func('int __stdcall ReadFile(intptr_t, void *, uint32_t, void *, void *)');
const setInfo = kernel.func('int __stdcall SetFileInformationByHandle(intptr_t, int, void *, uint32_t)');
const close = kernel.func('int __stdcall CloseHandle(intptr_t)');

function matches(handle: number, path: string, expected: string): boolean {
  // BY_HANDLE_FILE_INFORMATION: reject reparse points and hard links. Check
  // the actual handle path as well, including redirects higher in the tree.
  const info = new Uint32Array(13);
  if (!fileInfo(handle, info) || (info[0] & 0x400) || info[10] !== 1) return false;
  const target = toNamespacedPath(path);
  const buf = Buffer.alloc((target.length + 1) * 2);
  if (finalPath(handle, buf, target.length + 1, 0) !== target.length
    || buf.toString('utf16le', 0, target.length * 2).toLowerCase() !== target.toLowerCase()) return false;
  const bytes = Buffer.alloc(16);
  const count = new Uint32Array(1);
  if (!read(handle, bytes, bytes.length, count, null)) return false;
  const content = bytes.toString('latin1', 0, count[0]);
  return content === expected || (!!expected && content === `${expected}\n`);
}

export function reclaimPair(dir: string, pid: number): string {
  const root = parse(dir).root;
  if (!/^[a-z]:\\$/i.test(root) || driveType(root) !== 3) return 'not-local-fixed-drive';
  // The handle reports long names even when TEMP contains an 8.3 alias.
  // Expand spelling only: realpath would also bless a redirected session.
  if (dir.includes('~')) {
    const size = longPath(dir, null, 0);
    if (!size) return 'directory-unavailable';
    const buf = Buffer.alloc(size * 2);
    if (longPath(dir, buf, size) !== size - 1) return 'directory-unavailable';
    dir = buf.toString('utf16le', 0, (size - 1) * 2);
  }
  if (pidLiveness(pid) !== false) return 'death-unconfirmed';
  const handles: number[] = [];
  try {
    for (const extension of ['hold', 'lock']) {
      const path = join(dir, `inuse.${pid}.${extension}`);
      // GENERIC_READ | DELETE, no sharing, OPEN_EXISTING, OPEN_REPARSE_POINT.
      const handle = open(path, 0x80010000, 0, null, 3, 0x200000, null);
      if (handle === -1) return `${extension}-unavailable`;
      handles.push(handle);
      if (!matches(handle, path, extension === 'hold' ? '' : String(pid))) return `${extension}-unexpected`;
    }
    // Keep both handles exclusive through the last probe and disposition.
    // Remove the occupancy marker first; a leftover hold alone cannot block resume.
    if (pidLiveness(pid) !== false) return 'death-unconfirmed';
    const remove = (handle: number) => setInfo(handle, 4 /* FileDispositionInfo */, Buffer.of(1), 1);
    if (!remove(handles[1])) return 'lock-delete-failed';
    return remove(handles[0]) ? 'removed' : 'hold-delete-failed';
  } finally {
    for (const handle of handles.reverse()) close(handle);
  }
}
