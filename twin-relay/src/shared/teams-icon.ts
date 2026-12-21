// Copyright (c) Microsoft Corporation.
// Licensed under the MIT License.

import sharp, { type Metadata as SharpMetadata } from 'sharp';

export type TeamsIconKind = 'color' | 'outline';

export const TEAMS_ICON_MAX_BYTES = 64 * 1024;
export const TEAMS_ICON_UPLOAD_MAX_BYTES = 8 * 1024 * 1024;
export const TEAMS_ICON_MAX_DIMENSION = 8192;
export const TEAMS_ICON_MAX_PIXELS = 20_000_000;
export const TEAMS_ICON_MAX_CONCURRENT_UPLOADS = 2;
export const TEAMS_ICON_SUPPORTED_FORMATS = ['png', 'jpeg', 'webp'] as const;
export const TEAMS_ICON_PROCESSOR = Object.freeze({
  sharp: sharp.versions.sharp,
  vips: sharp.versions.vips,
});

const PNG_SIGNATURE = Buffer.from([0x89, 0x50, 0x4e, 0x47, 0x0d, 0x0a, 0x1a, 0x0a]);
const SPECS: Record<TeamsIconKind, { label: string; width: number; height: number }> = {
  color: { label: 'Color', width: 192, height: 192 },
  outline: { label: 'Outline', width: 32, height: 32 },
};
const MAX_QUEUED_PROCESSING = 8;

// A B1 relay has limited memory. Multer separately caps in-flight upload
// buffers; these settings bound libvips cache, threads, and decoded work.
sharp.cache({ memory: 32, files: 0, items: 16 });
sharp.concurrency(1);

let activeProcessing = 0;
const processingWaiters: Array<() => void> = [];

export class TeamsIconError extends Error {}
export class TeamsIconBusyError extends TeamsIconError {}

function invalid(kind: TeamsIconKind, detail: string): never {
  throw new TeamsIconError(`${SPECS[kind].label} icon ${detail}`);
}

async function withProcessingSlot<T>(work: () => Promise<T>): Promise<T> {
  let inheritedSlot = false;
  if (activeProcessing >= TEAMS_ICON_MAX_CONCURRENT_UPLOADS) {
    if (processingWaiters.length >= MAX_QUEUED_PROCESSING) {
      throw new TeamsIconBusyError('Image processing is busy. Please try again in a moment.');
    }
    await new Promise<void>((resolve) => processingWaiters.push(resolve));
    inheritedSlot = true;
  }
  if (!inheritedSlot) activeProcessing += 1;
  try {
    return await work();
  } finally {
    const next = processingWaiters.shift();
    if (next) next();
    else activeProcessing -= 1;
  }
}

function decodeOptions() {
  return {
    failOn: 'warning' as const,
    limitInputPixels: TEAMS_ICON_MAX_PIXELS,
    pages: 1,
    sequentialRead: true,
  };
}

function decodedError(kind: TeamsIconKind, err: unknown): never {
  const message = (err as Error)?.message ?? String(err);
  if (/pixel limit|Input image exceeds pixel limit/i.test(message)) {
    invalid(kind, `must contain no more than ${TEAMS_ICON_MAX_PIXELS.toLocaleString('en-US')} pixels`);
  }
  invalid(kind, 'could not be decoded safely; choose a valid PNG, JPEG, or WebP image');
}

function hasTransparency(rgba: Buffer): boolean {
  for (let i = 3; i < rgba.length; i += 4) {
    if (rgba[i] < 255) return true;
  }
  return false;
}

async function encodeCanonicalPng(
  rgba: Buffer,
  width: number,
  height: number,
): Promise<Buffer> {
  const attempts: Array<{ palette?: boolean; colours?: number; dither?: number }> = [
    {},
    { palette: true, colours: 256, dither: 0 },
    { palette: true, colours: 128, dither: 0 },
    { palette: true, colours: 64, dither: 0 },
  ];
  for (const attempt of attempts) {
    const png = await sharp(rgba, { raw: { width, height, channels: 4 } })
      .png({
        compressionLevel: 9,
        adaptiveFiltering: false,
        effort: 10,
        ...attempt,
      })
      .toBuffer();
    if (png.length <= TEAMS_ICON_MAX_BYTES) return png;
  }
  throw new TeamsIconError(
    `Processed icon could not fit the ${TEAMS_ICON_MAX_BYTES.toLocaleString('en-US')}-byte Teams storage limit.`,
  );
}

/**
 * Decode untrusted bytes, auto-orient, center-crop without stretching, and
 * emit a metadata-free canonical Teams PNG. Filename and MIME are ignored.
 */
export async function processTeamsIcon(bytes: Buffer, kind: TeamsIconKind): Promise<Buffer> {
  const spec = SPECS[kind];
  if (!Buffer.isBuffer(bytes) || bytes.length === 0) {
    invalid(kind, 'must be a non-empty PNG, JPEG, or WebP image');
  }

  if (bytes.length > TEAMS_ICON_UPLOAD_MAX_BYTES) {
    invalid(
      kind,
      `upload must be no larger than 8 MiB (${TEAMS_ICON_UPLOAD_MAX_BYTES.toLocaleString('en-US')} bytes); selected file is ${bytes.length.toLocaleString('en-US')} bytes`,
    );
  }

  return withProcessingSlot(async () => {
    let metadata: SharpMetadata;
    try {
      metadata = await sharp(bytes, decodeOptions()).metadata();
    } catch (err) {
      decodedError(kind, err);
    }
    if (!TEAMS_ICON_SUPPORTED_FORMATS.includes(metadata.format as typeof TEAMS_ICON_SUPPORTED_FORMATS[number])) {
      invalid(kind, 'must be a PNG, JPEG, or WebP image');
    }
    const width = metadata.width ?? 0;
    const height = metadata.height ?? 0;
    if (!width || !height) invalid(kind, 'has no readable dimensions');
    if (width > TEAMS_ICON_MAX_DIMENSION || height > TEAMS_ICON_MAX_DIMENSION) {
      invalid(
        kind,
        `dimensions must not exceed ${TEAMS_ICON_MAX_DIMENSION.toLocaleString('en-US')}×${TEAMS_ICON_MAX_DIMENSION.toLocaleString('en-US')} pixels; selected image is ${width.toLocaleString('en-US')}×${height.toLocaleString('en-US')}`,
      );
    }
    if (width * height > TEAMS_ICON_MAX_PIXELS) {
      invalid(
        kind,
        `must contain no more than ${TEAMS_ICON_MAX_PIXELS.toLocaleString('en-US')} pixels; selected image has ${(width * height).toLocaleString('en-US')}`,
      );
    }
    if ((metadata.pages ?? 1) !== 1) {
      invalid(kind, 'must be a single-frame image; animated images are not supported');
    }

    let rgba: Buffer;
    try {
      ({ data: rgba } = await sharp(bytes, decodeOptions())
        .autoOrient()
        .resize(spec.width, spec.height, {
          fit: 'cover',
          position: 'centre',
          kernel: sharp.kernel.lanczos3,
        })
        .toColourspace('srgb')
        .ensureAlpha()
        .raw()
        .toBuffer({ resolveWithObject: true }));
    } catch (err) {
      decodedError(kind, err);
    }
    if (kind === 'outline' && !hasTransparency(rgba)) {
      invalid(kind, 'must include transparent pixels (Teams uses a white mark on a transparent background)');
    }

    const png = await encodeCanonicalPng(rgba, spec.width, spec.height);
    if (!png.subarray(0, PNG_SIGNATURE.length).equals(PNG_SIGNATURE)) {
      throw new TeamsIconError('Image processing did not produce a valid PNG.');
    }
    return png;
  });
}

/** Derive a white/transparent 32px mark from a validated color icon. */
export async function outlineFromColor(color: Buffer): Promise<Buffer> {
  await validateTeamsIcon(color, 'color');
  const rgba = await sharp(color).resize(28, 28).ensureAlpha().raw().toBuffer();
  const transparent = hasTransparency(rgba);
  for (let i = 0; i < rgba.length; i += 4) {
    const darkness = 255 - Math.round(.2126 * rgba[i] + .7152 * rgba[i + 1] + .0722 * rgba[i + 2]);
    rgba[i + 3] = transparent ? rgba[i + 3] : Math.max(24, darkness);
    rgba[i] = rgba[i + 1] = rgba[i + 2] = 255;
  }
  const png = await sharp(rgba, { raw: { width: 28, height: 28, channels: 4 } })
    .extend({ top: 2, bottom: 2, left: 2, right: 2, background: { r: 0, g: 0, b: 0, alpha: 0 } })
    .png().toBuffer();
  return processTeamsIcon(png, 'outline');
}

/** Fully decode an already-canonical stored/shipped PNG and check its contract. */
export async function validateTeamsIcon(bytes: Buffer, kind: TeamsIconKind): Promise<void> {
  const spec = SPECS[kind];
  if (bytes.length > TEAMS_ICON_MAX_BYTES) {
    invalid(kind, `must be no larger than 64 KiB (${TEAMS_ICON_MAX_BYTES.toLocaleString('en-US')} bytes)`);
  }
  if (!bytes.subarray(0, PNG_SIGNATURE.length).equals(PNG_SIGNATURE)) {
    invalid(kind, 'must be a valid PNG file');
  }
  let metadata: SharpMetadata;
  try {
    metadata = await sharp(bytes, {
      failOn: 'warning',
      limitInputPixels: spec.width * spec.height,
      pages: 1,
    }).metadata();
    await sharp(bytes, {
      failOn: 'warning',
      limitInputPixels: spec.width * spec.height,
      pages: 1,
    }).raw().toBuffer();
  } catch {
    invalid(kind, 'must be a valid PNG file');
  }
  if (metadata.format !== 'png' || metadata.width !== spec.width || metadata.height !== spec.height) {
    invalid(kind, `must be a ${spec.width}×${spec.height} PNG`);
  }
}
