import { readFileSync, writeFileSync } from 'node:fs';
import { deflateSync } from 'node:zlib';
import sharp from 'sharp';
import { outlineFromColor } from '../src/shared/teams-icon.ts';

function crc32(buf) {
  let c, n;
  const table = new Uint32Array(256);
  for (n = 0; n < 256; n++) {
    c = n;
    for (let k = 0; k < 8; k++) c = (c & 1) ? (0xedb88320 ^ (c >>> 1)) : (c >>> 1);
    table[n] = c >>> 0;
  }
  let crc = 0xffffffff;
  for (let i = 0; i < buf.length; i++) crc = (crc >>> 8) ^ table[(crc ^ buf[i]) & 0xff];
  return (crc ^ 0xffffffff) >>> 0;
}

function chunk(type, data) {
  const len = Buffer.alloc(4); len.writeUInt32BE(data.length, 0);
  const t = Buffer.from(type, 'ascii');
  const crc = Buffer.alloc(4); crc.writeUInt32BE(crc32(Buffer.concat([t, data])), 0);
  return Buffer.concat([len, t, data, crc]);
}

function makePng(w, h, rgba) {
  const sig = Buffer.from([0x89, 0x50, 0x4e, 0x47, 0x0d, 0x0a, 0x1a, 0x0a]);
  const ihdr = Buffer.alloc(13);
  ihdr.writeUInt32BE(w, 0);
  ihdr.writeUInt32BE(h, 4);
  ihdr[8] = 8; ihdr[9] = 6; ihdr[10] = 0; ihdr[11] = 0; ihdr[12] = 0;
  const raw = Buffer.alloc((w * 4 + 1) * h);
  for (let y = 0; y < h; y++) {
    raw[y * (w * 4 + 1)] = 0;
    for (let x = 0; x < w; x++) {
      const o = y * (w * 4 + 1) + 1 + x * 4;
      raw[o] = rgba[0]; raw[o + 1] = rgba[1]; raw[o + 2] = rgba[2]; raw[o + 3] = rgba[3];
    }
  }
  const idat = deflateSync(raw);
  const iend = Buffer.alloc(0);
  return Buffer.concat([sig, chunk('IHDR', ihdr), chunk('IDAT', idat), chunk('IEND', iend)]);
}

// Color icon: 192x192 solid blue.
writeFileSync('public/default-color.png', makePng(192, 192, [79, 107, 237, 255]));
// Keep the favicon's white mark, not its gradient tile. Reuse the upload
// converter for the 28px mark, 2px transparent padding and canonical PNG.
const favicon = readFileSync(new URL('../public/favicon.svg', import.meta.url), 'utf8');
const tile = /<rect\b[^>]*fill="url\(#g\)"[^>]*\/>/;
if (!tile.test(favicon)) throw new Error('Favicon background changed; update the default outline extraction.');
const mark = await sharp(Buffer.from(favicon.replace(tile, '')))
  .resize(192, 192).png().toBuffer();
writeFileSync('public/default-outline.png', await outlineFromColor(mark));
console.log('icons written');
