// Copyright (c) Microsoft Corporation.
// Licensed under the MIT License.

// Safe, user-facing names for Teams package downloads.

export const ZIP_FILENAME_FALLBACK = 'Twin-App';

const CONTROL_CHARS = /[\u0000-\u001F\u007F-\u009F]/gu;
const ILLEGAL_FILENAME_CHARS = /[<>:"/\\|?*]/gu;
const CONNECTORS = /[\s_\-\u2010-\u2015]+/gu;
const RESERVED_WINDOWS_NAMES = /^(?:CON|PRN|AUX|NUL|COM[1-9]|LPT[1-9])(?:\..*)?$/iu;
const TRAILING_ZIP = /\.zip$/iu;

function trimWindowsEdges(value: string): string {
  return value.replace(/^[. ]+|[. ]+$/gu, '');
}

function stripZipExtension(value: string): string {
  let result = value;
  do {
    const before = result;
    result = trimWindowsEdges(result);
    if (TRAILING_ZIP.test(result)) result = result.slice(0, -4);
    if (result === before) return result;
  } while (true);
}

function truncateCodePoints(value: string, max = 120): string {
  return Array.from(value).slice(0, max).join('');
}

/** Normalize a bot display name into one safe, human-readable .zip filename. */
export function normalizeZipFilename(displayName: unknown, version?: string): string {
  if (version !== undefined && (!/^\d+\.\d+\.\d+$/.test(version) || version.length > 64)) {
    throw new Error('Invalid Teams app version for ZIP filename.');
  }
  const suffix = version === undefined ? '' : `-v${version}`;
  let stem = typeof displayName === 'string' ? displayName.normalize('NFC') : '';
  // Drop malformed UTF-16 too, so RFC 5987 encoding below cannot throw.
  stem = stem.replace(/[\uD800-\uDBFF](?![\uDC00-\uDFFF])|(?<![\uD800-\uDBFF])[\uDC00-\uDFFF]/gu, '');
  stem = stripZipExtension(stem)
    .replace(CONTROL_CHARS, ' ')
    .replace(ILLEGAL_FILENAME_CHARS, '-')
    .replace(CONNECTORS, '-')
    .replace(/^-+|-+$/gu, '');
  stem = trimWindowsEdges(truncateCodePoints(stem, 120 - suffix.length));

  if (!stem || RESERVED_WINDOWS_NAMES.test(stem)) stem = ZIP_FILENAME_FALLBACK;
  return `${stem}${suffix}.zip`;
}

function asciiFallbackFilename(filename: string, version?: string): string {
  const stem = filename.slice(0, -4)
    .normalize('NFKD')
    .replace(/[\u0300-\u036F]/gu, '')
    .replace(/[^\x20-\x7E]/gu, '-')
    .replace(/[^A-Za-z0-9 ._-]/gu, '-');
  return normalizeZipFilename(stem, version);
}

function encodeRfc5987(value: string): string {
  return encodeURIComponent(value).replace(/['()*]/gu, (char) =>
    `%${char.charCodeAt(0).toString(16).toUpperCase()}`);
}

/** Standards-compliant Content-Disposition value with ASCII and UTF-8 names. */
export function zipContentDisposition(displayName: unknown, version?: string): string {
  const filename = normalizeZipFilename(displayName, version);
  const ascii = asciiFallbackFilename(normalizeZipFilename(displayName), version);
  return `attachment; filename="${ascii}"; filename*=UTF-8''${encodeRfc5987(filename)}`;
}
