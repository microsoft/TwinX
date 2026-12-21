// Copyright (c) Microsoft Corporation.
// Licensed under the MIT License.

import assert from 'node:assert/strict';
import { createHash, createHmac } from 'node:crypto';
import http from 'node:http';
import { readFileSync } from 'node:fs';
import test from 'node:test';
import express from 'express';
import JSZip from 'jszip';
import sharp from 'sharp';

import {
  BOT_DISPLAY_NAME_MAX_LENGTH,
  BotsRepo,
  normalizeBotDisplayName,
} from '../dist/registry/bots-repo.js';
import {
  buildUserList,
  buildPortalRouter,
  queryAdminBots,
  queryAdminUsers,
} from '../dist/portal/routes.js';
import {
  renderAdminBots,
  renderBotDetail,
  renderRegisterForm,
  renderUsersList,
} from '../dist/portal/pages.js';
import {
  botIconToTableBinary,
  tableIconToBase64,
} from '../dist/registry/table-backend.js';
import {
  TEAMS_ICON_MAX_BYTES,
  TEAMS_ICON_MAX_DIMENSION,
  TEAMS_ICON_MAX_PIXELS,
  TEAMS_ICON_UPLOAD_MAX_BYTES,
  TEAMS_ICON_SUPPORTED_FORMATS,
  processTeamsIcon,
  validateTeamsIcon,
} from '../dist/shared/teams-icon.js';
import { buildTeamsZip } from '../dist/portal/teams-zip.js';
import { buildAuth } from '../dist/portal/auth.js';
import { csrfHeaders, generation, sessionStore } from './fixtures/portal-session.mjs';

const OWNER = '00000000-0000-4000-8000-000000000001';
const BOT_ID = '11111111-1111-4111-8111-111111111111';
const BOT_ID_2 = '22222222-2222-4222-8222-222222222222';
const BOT_ID_3 = '44444444-4444-4444-8444-444444444444';
const BOT_ID_4 = '55555555-5555-4555-8555-555555555555';
const COOKIE_SECRET = 'bot-name-boundary-test-secret';
const session = { oid: OWNER, upn: 'owner@example.com', name: 'Owner Example' };
const DEFAULT_COLOR = readFileSync(new URL('../public/default-color.png', import.meta.url));
const DEFAULT_OUTLINE = readFileSync(new URL('../public/default-outline.png', import.meta.url));

class MemoryBackend {
  rows = [];
  writes = 0;
  revisions = 0;

  describe() { return 'memory:test'; }
  async init() {}
  async loadBots() { return this.rows.map((r) => ({ ...r })); }
  async upsertBot(row) {
    this.writes += 1;
    const revision = `e${++this.revisions}`;
    const i = this.rows.findIndex((r) => r.botAppId === row.botAppId);
    if (i < 0) this.rows.push({ ...row, revision });
    else this.rows[i] = { ...row, revision };
    return revision;
  }
  async deleteBot(botAppId) { this.rows = this.rows.filter((r) => r.botAppId !== botAppId); }
  async loadSetting() { return []; }
  async saveSetting() {}
  async loadUsers() { return []; }
  async upsertUser() {}
  async loadNotes() { return []; }
  async upsertNote() {}
  async close() {}
}

function bot(botAppId, displayName, ownerOid = OWNER, n = 1) {
  return {
    ownerOid,
    ownerUpn: `owner-${ownerOid.slice(-1)}@example.com`,
    ownerDisplayName: `Owner ${ownerOid.slice(-1)}`,
    botAppId,
    uamiName: '',
    uamiResourceId: '',
    azureBotName: '',
    displayName,
    manifestId: '33333333-3333-4333-8333-333333333333',
    iconColor: null,
    iconOutline: null,
    presetSlug: null,
    status: 'active',
    provisioningMode: 'manual',
    createdAt: n,
    updatedAt: n,
  };
}

function browserCookie(oid = OWNER) {
  const payload = {
    oid,
    upn: session.upn,
    name: session.name,
    exp: Date.now() + 60_000,
    authMode: 'browser',
    generation,
  };
  const body = Buffer.from(JSON.stringify(payload), 'utf8').toString('base64url');
  const mac = createHmac('sha256', COOKIE_SECRET).update('portal-session-v2:' + body).digest('base64url');
  return `twin_portal_session=${body}.${mac}`;
}

function writeHeaders(base, cookie, extra = {}) {
  return { cookie, origin: base, 'sec-fetch-site': 'same-origin', ...csrfHeaders(cookie, COOKIE_SECRET), ...extra };
}

async function startPortal(repo, overrides = {}) {
  const cfg = {
    port: 0,
    tenantId: 'tenant',
    appRegClientId: 'app',
    twinScope: 'twin.connect',
    publicBaseUrl: 'http://127.0.0.1',
    azureSubscriptionId: 'subscription',
    azureResourceGroup: 'resource-group',
    azureRegion: 'eastus2',
    runningOnAzure: false,
    registryDbPath: '',
    cookieSecret: COOKIE_SECRET,
    uamiClientId: '',
    admins: [],
    creatorBootstrap: [],
    settingsPath: '',
    offlineNotice: true,
    peerEnabled: true,
  };
  const app = express();
  // Match index.ts: the global JSON parser sees the request first, but must
  // leave multipart bodies for Multer.
  app.use(express.json({ limit: '4mb' }));
  app.use('/portal', buildPortalRouter({
    authFactory: (c, hooks) => buildAuth(c, { ...hooks, sessionStore }),
    cfg,
    repo,
    settings: { get: () => ({ allowedCreators: ['*@example.com'], dbAdmins: [], networkUsers: [OWNER] }) },
    adminSettings: { reload: async () => ({ creatorSelfEnrollmentEnabled: false, peerSelfEnrollmentEnabled: false }) },
    users: { upsertSignIn: async () => {}, listAll: () => [] },
    onRegistryChange() {},
    getConnectionInfo: () => ({ connected: false, connectedSince: null, ownerUpn: null }),
    kickBot: () => false,
    sendCommand: () => false,
    ...overrides,
  }));
  const server = await new Promise((resolve) => {
    const listener = app.listen(0, '127.0.0.1', () => resolve(listener));
  });
  const base = `http://127.0.0.1:${server.address().port}`;
  cfg.publicBaseUrl = base;
  return { server, base };
}

function crc32(bytes) {
  let crc = 0xffffffff;
  for (const byte of bytes) {
    crc ^= byte;
    for (let bit = 0; bit < 8; bit += 1) {
      crc = (crc >>> 1) ^ (crc & 1 ? 0xedb88320 : 0);
    }
  }
  return (crc ^ 0xffffffff) >>> 0;
}

function padPng(png, targetBytes) {
  const extra = targetBytes - png.length;
  assert.ok(extra >= 17, 'target leaves room for a tEXt chunk');
  assert.equal(png.subarray(-8, -4).toString('ascii'), 'IEND');
  const data = Buffer.alloc(extra - 12, 0x61);
  data.set(Buffer.from('pad\0'));
  const type = Buffer.from('tEXt');
  const chunk = Buffer.alloc(extra);
  chunk.writeUInt32BE(data.length, 0);
  type.copy(chunk, 4);
  data.copy(chunk, 8);
  chunk.writeUInt32BE(crc32(Buffer.concat([type, data])), chunk.length - 4);
  return Buffer.concat([png.subarray(0, -12), chunk, png.subarray(-12)]);
}

function uploadForm(botAppId, iconColor, iconOutline, opts = {}) {
  const form = new FormData();
  form.set('mode', 'manual');
  form.set('displayName', 'Icon boundary bot');
  form.set('botAppId', botAppId);
  form.set('consent', '1');
  form.set('iconMode-manual', 'upload');
  form.set(
    'iconColor',
    new Blob([iconColor], { type: opts.colorType ?? 'image/png' }),
    opts.colorName ?? 'color.png',
  );
  if (iconOutline) {
    form.set(
      'iconOutline',
      new Blob([iconOutline], { type: opts.outlineType ?? 'image/png' }),
      opts.outlineName ?? 'outline.png',
    );
  }
  return form;
}

function sha256(bytes) {
  return createHash('sha256').update(bytes).digest('hex');
}

async function sourceImage(width, height, paint, format = 'png') {
  const data = Buffer.alloc(width * height * 4);
  for (let y = 0; y < height; y += 1) {
    for (let x = 0; x < width; x += 1) {
      const [r, g, b, a = 255] = paint(x, y);
      const offset = (y * width + x) * 4;
      data[offset] = r;
      data[offset + 1] = g;
      data[offset + 2] = b;
      data[offset + 3] = a;
    }
  }
  const image = sharp(data, { raw: { width, height, channels: 4 } });
  if (format === 'jpeg') return image.jpeg({ quality: 90 }).toBuffer();
  if (format === 'webp') return image.webp({ quality: 90 }).toBuffer();
  return image.png().toBuffer();
}

async function rawPixel(bytes, x, y) {
  const { data, info } = await sharp(bytes).ensureAlpha().raw().toBuffer({ resolveWithObject: true });
  const offset = (y * info.width + x) * 4;
  return [...data.subarray(offset, offset + 4)];
}

function pngWithDimensions(png, width, height) {
  const out = Buffer.from(png);
  out.writeUInt32BE(width, 16);
  out.writeUInt32BE(height, 20);
  out.writeUInt32BE(crc32(out.subarray(12, 29)), 29);
  return out;
}

test('bot-name boundary accepts 30 and rejects 31 at creation', async () => {
  const backend = new MemoryBackend();
  const repo = new BotsRepo(backend);
  await repo.init();
  const name30 = 'a'.repeat(30);
  const name31 = 'b'.repeat(31);

  assert.equal(BOT_DISPLAY_NAME_MAX_LENGTH, 30);
  assert.equal(normalizeBotDisplayName(name30), name30);
  assert.throws(() => normalizeBotDisplayName(name31), /30 characters or fewer/);

  await repo.create({ ...bot(BOT_ID, name30), displayName: name30 });
  assert.equal(repo.getByBotAppId(BOT_ID).displayName, name30);
  await assert.rejects(
    repo.create({ ...bot(BOT_ID_2, name31), displayName: name31 }),
    /30 characters or fewer/,
  );
  assert.equal(repo.getByBotAppId(BOT_ID_2), null, '31-character create never reaches storage');

});

test('portal validates bot names only at creation and exposes no rename route', async () => {
  const backend = new MemoryBackend();
  const repo = new BotsRepo(backend);
  await repo.init();
  const { server, base } = await startPortal(repo);
  const cookie = browserCookie();
  try {
    const create30 = new FormData();
    create30.set('mode', 'manual');
    create30.set('displayName', 'n'.repeat(30));
    create30.set('botAppId', BOT_ID);
    create30.set('consent', '1');
    const acceptedCreate = await fetch(`${base}/portal/register`, {
      method: 'POST', headers: writeHeaders(base, cookie), body: create30, redirect: 'manual',
    });

    test('capability card write is owner-only and persists through the portal route', async () => {
      const backend = new MemoryBackend();
      const repo = new BotsRepo(backend);
      await repo.init();
      await repo.create(bot(BOT_ID, 'Capability Bot'));
      let authoritativeCard;
      const { server, base } = await startPortal(repo, {
        readPeerCapabilityCard: async () => authoritativeCard,
        writePeerCapabilityCard: async (_botAppId, input) => {
          assert.equal(input.expectedVersion, authoritativeCard?.version ?? 0);
          authoritativeCard = {
            capabilities: input.capabilities,
            interests: input.interests,
            availability: input.availability,
            published: input.published,
            version: (authoritativeCard?.version ?? 0) + 1,
            updatedAt: '2026-10-11T08:00:00.000Z',
            ...(input.published ? { publishedAt: '2026-10-11T08:00:00.000Z' } : {}),
          };
          return authoritativeCard;
        },
      });
      try {
        const body = JSON.stringify({
          expectedVersion: 0,
          capabilities: ['Sample inventory analysis'],
          interests: ['Supply planning'],
          availability: 'limited',
          published: true,
        });
        const denied = await fetch(`${base}/portal/network/bots/${BOT_ID}/capability-card`, {
          method: 'POST',
          headers: writeHeaders(base, browserCookie('99999999-9999-4999-8999-999999999999'), {
            'content-type': 'application/json',
          }),
          body,
          redirect: 'manual',
        });
        assert.equal(denied.status, 403);
        assert.equal(authoritativeCard, undefined);

        const accepted = await fetch(`${base}/portal/network/bots/${BOT_ID}/capability-card`, {
          method: 'POST',
          headers: writeHeaders(base, browserCookie(), {
            'content-type': 'application/json',
          }),
          body,
          redirect: 'manual',
        });
        assert.equal(accepted.status, 200);
        assert.equal((await accepted.json()).capabilityCard.version, 1);
        assert.deepEqual(authoritativeCard.capabilities, [
          'Sample inventory analysis',
        ]);
        assert.equal(authoritativeCard.availability, 'limited');
        assert.equal(repo.getByBotAppId(BOT_ID).capabilityCard, undefined);
      } finally {
        await new Promise((resolve) => server.close(resolve));
      }
    });
    assert.equal(acceptedCreate.status, 302);
    assert.equal(repo.getByBotAppId(BOT_ID).displayName, 'n'.repeat(30));

    const create31 = new FormData();
    create31.set('mode', 'manual');
    create31.set('displayName', 'x'.repeat(31));
    create31.set('botAppId', BOT_ID_2);
    create31.set('consent', '1');
    const rejectedCreate = await fetch(`${base}/portal/register`, {
      method: 'POST', headers: writeHeaders(base, cookie), body: create31, redirect: 'manual',
    });
    assert.equal(rejectedCreate.status, 400);
    assert.match(await rejectedCreate.text(), /30 characters or fewer/);
    assert.equal(repo.getByBotAppId(BOT_ID_2), null);

    const rename = await fetch(`${base}/portal/bots/${BOT_ID}/display-name`, {
      method: 'POST',
      headers: writeHeaders(base, cookie, { 'content-type': 'application/x-www-form-urlencoded' }),
      body: new URLSearchParams({ displayName: 'e'.repeat(30) }),
      redirect: 'manual',
    });
    assert.equal(rename.status, 404);
    assert.equal(repo.getByBotAppId(BOT_ID).displayName, 'n'.repeat(30));
  } finally {
    await new Promise((resolve) => server.close(resolve));
  }
});

test('image processor center-crops horizontal and vertical sources deterministically', async () => {
  const horizontal = await sourceImage(10, 4, (x) => (
    x < 3 ? [255, 0, 0, 255] : x > 6 ? [0, 0, 255, 255] : [0, 255, 0, 255]
  ));
  const vertical = await sourceImage(4, 10, (_x, y) => (
    y < 3 ? [255, 0, 0, 255] : y > 6 ? [0, 0, 255, 255] : [0, 255, 0, 255]
  ));

  const horizontalPng = await processTeamsIcon(horizontal, 'color');
  const verticalPng = await processTeamsIcon(vertical, 'color');
  assert.deepEqual(await rawPixel(horizontalPng, 96, 96), [0, 255, 0, 255]);
  assert.deepEqual(await rawPixel(verticalPng, 96, 96), [0, 255, 0, 255]);
  assert.equal(sha256(await processTeamsIcon(horizontal, 'color')), sha256(horizontalPng));
  for (const png of [horizontalPng, verticalPng]) {
    assert.deepEqual(png.subarray(0, 8), Buffer.from([0x89, 0x50, 0x4e, 0x47, 0x0d, 0x0a, 0x1a, 0x0a]));
    assert.ok(png.length <= TEAMS_ICON_MAX_BYTES);
    assert.deepEqual(
      { format: (await sharp(png).metadata()).format, width: (await sharp(png).metadata()).width, height: (await sharp(png).metadata()).height },
      { format: 'png', width: 192, height: 192 },
    );
    await validateTeamsIcon(png, 'color');
  }
});

test('image processor preserves transparency and accepts content-sniffed JPEG/WebP', async () => {
  const transparent = await sourceImage(64, 64, (x, y) => (
    x >= 16 && x < 48 && y >= 16 && y < 48 ? [255, 255, 255, 255] : [0, 0, 0, 0]
  ));
  const outline = await processTeamsIcon(transparent, 'outline');
  const outlineMetadata = await sharp(outline).metadata();
  const outlineRaw = await sharp(outline).ensureAlpha().raw().toBuffer();
  assert.equal(outlineMetadata.width, 32);
  assert.equal(outlineMetadata.height, 32);
  assert.equal(outlineRaw.filter((_byte, i) => i % 4 === 3).includes(0), true);
  await validateTeamsIcon(outline, 'outline');

  const jpeg = await sharp(await sourceImage(400, 200, () => [20, 90, 180, 255], 'jpeg'))
    .withMetadata({ orientation: 6, density: 300 })
    .jpeg({ quality: 90 })
    .toBuffer();
  const webp = await sourceImage(200, 400, () => [180, 90, 20, 255], 'webp');
  assert.ok((await sharp(jpeg).metadata()).exif, 'fixture carries metadata to strip');
  assert.deepEqual(TEAMS_ICON_SUPPORTED_FORMATS, ['png', 'jpeg', 'webp']);
  for (const source of [jpeg, webp]) {
    const png = await processTeamsIcon(source, 'color');
    const metadata = await sharp(png).metadata();
    assert.deepEqual({ format: metadata.format, width: metadata.width, height: metadata.height }, {
      format: 'png', width: 192, height: 192,
    });
    assert.equal(metadata.exif, undefined);
    assert.equal(metadata.icc, undefined);
    assert.ok(png.length <= TEAMS_ICON_MAX_BYTES);
  }
  const opaqueOutline = await sourceImage(32, 32, () => [255, 255, 255, 255]);
  await assert.rejects(
    processTeamsIcon(opaqueOutline, 'outline'),
    /must include transparent pixels/,
  );
});

test('existing exact Teams PNGs keep the same visible pixels', async () => {
  for (const [kind, source] of [['color', DEFAULT_COLOR], ['outline', DEFAULT_OUTLINE]]) {
    const before = await sharp(source).ensureAlpha().raw().toBuffer();
    const canonical = await processTeamsIcon(source, kind);
    const after = await sharp(canonical).ensureAlpha().raw().toBuffer();
    assert.equal(after.length, before.length);
    for (let i = 0; i < before.length; i += 4) {
      assert.equal(after[i + 3], before[i + 3], `alpha at pixel ${i / 4}`);
      if (before[i + 3] > 0) {
        assert.deepEqual(after.subarray(i, i + 3), before.subarray(i, i + 3), `visible RGB at pixel ${i / 4}`);
      }
    }
  }
});

test('high-entropy color output falls back to deterministic palette PNG under 64 KiB', async () => {
  const rgba = Buffer.alloc(192 * 192 * 4);
  let state = 0x9e3779b9;
  for (let i = 0; i < rgba.length; i += 4) {
    state ^= state << 13;
    state ^= state >>> 17;
    state ^= state << 5;
    rgba[i] = state & 255;
    rgba[i + 1] = (state >>> 8) & 255;
    rgba[i + 2] = (state >>> 16) & 255;
    rgba[i + 3] = 255;
  }
  const source = await sharp(rgba, { raw: { width: 192, height: 192, channels: 4 } })
    .png({ compressionLevel: 9, palette: false })
    .toBuffer();
  assert.ok(source.length > TEAMS_ICON_MAX_BYTES, 'fixture must exercise palette fallback');
  const first = await processTeamsIcon(source, 'color');
  const second = await processTeamsIcon(source, 'color');
  assert.ok(first.length <= TEAMS_ICON_MAX_BYTES);
  assert.equal(sha256(first), sha256(second));
});

test('portal accepts disguised image content and stores canonical PNGs', async () => {
  const backend = new MemoryBackend();
  const repo = new BotsRepo(backend);
  await repo.init();
  const { server, base } = await startPortal(repo);
  const cookie = browserCookie();
  const jpeg = await sourceImage(320, 180, () => [10, 120, 200, 255], 'jpeg');
  const outline = await sourceImage(64, 64, (x, y) => (
    x > 15 && x < 48 && y > 15 && y < 48 ? [255, 255, 255, 255] : [0, 0, 0, 0]
  ));
  try {
    const accepted = await fetch(`${base}/portal/register`, {
      method: 'POST',
      headers: writeHeaders(base, cookie),
      body: uploadForm(BOT_ID_3, jpeg, outline, {
        colorType: 'text/plain',
        colorName: 'pretends-to-be-text.png',
        outlineType: 'application/octet-stream',
        outlineName: 'outline.jpg',
      }),
      redirect: 'manual',
    });

    assert.equal(accepted.status, 302);
    const saved = repo.getByBotAppId(BOT_ID_3);
    assert.equal((await sharp(saved.iconColor).metadata()).format, 'png');
    assert.equal((await sharp(saved.iconColor).metadata()).width, 192);
    assert.equal((await sharp(saved.iconOutline).metadata()).width, 32);
    assert.ok(saved.iconColor.length <= TEAMS_ICON_MAX_BYTES);
    assert.ok(saved.iconOutline.length <= TEAMS_ICON_MAX_BYTES);
    const noOutline = await fetch(`${base}/portal/register`, {
      method: 'POST', headers: writeHeaders(base, cookie), body: uploadForm(BOT_ID_4, jpeg), redirect: 'manual',
    });
    assert.equal(noOutline.status, 302);
    assert.equal(repo.getByBotAppId(BOT_ID_4).iconOutline, null, 'omission uses the default at download time');
  } finally {
    await new Promise((resolve) => server.close(resolve));
  }
});

test('portal surfaces byte, dimension, pixel-bomb, and corrupt-data errors before storage', async () => {
  const backend = new MemoryBackend();
  const repo = new BotsRepo(backend);
  await repo.init();
  const { server, base } = await startPortal(repo);
  const cookie = browserCookie();
  const overDimension = pngWithDimensions(DEFAULT_COLOR, TEAMS_ICON_MAX_DIMENSION + 1, 1);
  const pixelBomb = pngWithDimensions(DEFAULT_COLOR, 5000, 5000);
  try {
    const cases = [
      {
        id: '60000000-0000-4000-8000-000000000001',
        bytes: Buffer.alloc(TEAMS_ICON_UPLOAD_MAX_BYTES + 1),
        message: /Each source image must be no larger than 8 MiB \(8,388,608 bytes\)/,
      },
      {
        id: '60000000-0000-4000-8000-000000000002',
        bytes: overDimension,
        message: /dimensions must not exceed 8,192×8,192 pixels/,
      },
      {
        id: '60000000-0000-4000-8000-000000000003',
        bytes: pixelBomb,
        message: /must contain no more than 20,000,000 pixels/,
      },
      {
        id: '60000000-0000-4000-8000-000000000004',
        bytes: Buffer.from('corrupt bytes wearing an image MIME'),
        message: /could not be decoded safely/,
      },
      {
        id: '60000000-0000-4000-8000-000000000005',
        bytes: Buffer.from('<svg xmlns="http://www.w3.org/2000/svg" width="192" height="192"><rect width="192" height="192"/></svg>'),
        message: /must be a PNG, JPEG, or WebP image/,
      },
    ];
    for (const entry of cases) {
      const response = await fetch(`${base}/portal/register`, {
        method: 'POST',
        headers: writeHeaders(base, cookie),
        body: uploadForm(entry.id, entry.bytes, null, {
          colorType: 'image/png',
          colorName: 'trusted-looking.png',
        }),
        redirect: 'manual',
      });
      assert.equal(response.status, 400);
      assert.match(await response.text(), entry.message);
      assert.equal(repo.getByBotAppId(entry.id), null);
    }
    assert.equal(backend.writes, 0);
  } finally {
    await new Promise((resolve) => server.close(resolve));
  }
});

test('portal caps concurrent multipart buffering with a visible busy response', async () => {
  const backend = new MemoryBackend();
  const repo = new BotsRepo(backend);
  await repo.init();
  const { server, base } = await startPortal(repo);
  const cookie = browserCookie();
  const held = [];
  try {
    const target = new URL(`${base}/portal/register`);
    for (let i = 0; i < 2; i += 1) {
      const boundary = `held-${i}`;
      const req = http.request({
        hostname: target.hostname,
        port: target.port,
        path: target.pathname,
        method: 'POST',
        headers: writeHeaders(base, cookie, {
          'content-type': `multipart/form-data; boundary=${boundary}`,
        }),
      });
      req.on('error', () => {});
      req.write(`--${boundary}\r\nContent-Disposition: form-data; name="iconColor"; filename="held.png"\r\nContent-Type: image/png\r\n\r\n`);
      held.push(req);
    }
    await new Promise((resolve) => setTimeout(resolve, 100));
    const response = await fetch(`${base}/portal/register`, {
      method: 'POST',
      headers: writeHeaders(base, cookie),
      body: uploadForm(BOT_ID_4, DEFAULT_COLOR),
      redirect: 'manual',
    });
    assert.equal(response.status, 503);
    assert.match(await response.text(), /Image processing is busy/);
    assert.equal(backend.writes, 0);
  } finally {
    held.forEach((req) => req.destroy());
    await new Promise((resolve) => setTimeout(resolve, 50));
    await new Promise((resolve) => server.close(resolve));
  }
});

test('icon storage uses binary while preserving legacy base64 rows', async () => {
  const raw = Buffer.alloc(TEAMS_ICON_MAX_BYTES, 0xa5);
  const base64 = raw.toString('base64');
  assert.equal(base64.length, 87_384);
  assert.deepEqual(Buffer.from(botIconToTableBinary(base64)), raw);
  assert.equal(tableIconToBase64(raw), base64);
  assert.equal(tableIconToBase64(base64), base64);

  assert.equal(Buffer.alloc(24_576).toString('base64').length, 32_768);
  assert.equal(Buffer.alloc(24_577).toString('base64').length, 32_772);
  assert.equal(Buffer.alloc(30 * 1024).toString('base64').length, 40_960);

  const backend = new MemoryBackend();
  const repo = new BotsRepo(backend);
  await repo.init();
  await assert.rejects(
    repo.create({ ...bot(BOT_ID_3, 'Invalid icon'), iconColor: Buffer.from('not a png') }),
    /could not be decoded safely/,
  );
  assert.equal(backend.writes, 0, 'write-boundary validation runs before the backend');
});

test('PNG validator accepts shipped icons and detects corrupted content', async () => {
  await validateTeamsIcon(DEFAULT_COLOR, 'color');
  await validateTeamsIcon(DEFAULT_OUTLINE, 'outline');
  const corrupt = Buffer.from(DEFAULT_COLOR);
  const idat = corrupt.indexOf(Buffer.from('IDAT'));
  assert.ok(idat > 0);
  corrupt[idat + 8] ^= 1;
  await assert.rejects(validateTeamsIcon(corrupt, 'color'), /valid PNG/);
});

test('repo, Table binary, and Teams ZIP keep the same canonical PNG bytes', async () => {
  const backend = new MemoryBackend();
  const repo = new BotsRepo(backend);
  await repo.init();
  const colorSource = await sourceImage(300, 180, () => [30, 120, 220, 255], 'jpeg');
  const outlineSource = await sourceImage(80, 120, (x, y) => (
    x > 20 && x < 60 && y > 30 && y < 90 ? [255, 255, 255, 255] : [0, 0, 0, 0]
  ));
  const saved = await repo.create({
    ...bot(BOT_ID, 'Canonical ZIP'),
    iconColor: colorSource,
    iconOutline: outlineSource,
  });
  const tableColor = Buffer.from(botIconToTableBinary(backend.rows[0].iconColor));
  const tableOutline = Buffer.from(botIconToTableBinary(backend.rows[0].iconOutline));
  assert.equal(sha256(tableColor), sha256(saved.iconColor));
  assert.equal(sha256(tableOutline), sha256(saved.iconOutline));

  const { buffer } = await buildTeamsZip({
    bot: saved,
    botHostname: 'example.test',
    issuedToOid: OWNER,
    cfg: {
      publicBaseUrl: 'https://example.test',
      tenantId: 'tenant',
      appRegClientId: 'audience',
      twinScope: 'twin.connect',
    },
  });
  const zip = await JSZip.loadAsync(buffer);
  const zipColor = await zip.file('color.png').async('nodebuffer');
  const zipOutline = await zip.file('outline.png').async('nodebuffer');
  for (const [kind, bytes, expected] of [
    ['color', zipColor, saved.iconColor],
    ['outline', zipOutline, saved.iconOutline],
  ]) {
    assert.equal(sha256(bytes), sha256(expected));
    assert.ok(bytes.length <= TEAMS_ICON_MAX_BYTES);
    await validateTeamsIcon(bytes, kind);
  }
});

test('only create inputs expose the 30-character constraint', () => {
  const register = renderRegisterForm({
    session, role: 'creator', publicBaseUrl: 'https://example.test', presets: [],
  });
  assert.equal((register.match(/name="displayName" required maxlength="30"/g) ?? []).length, 1);
  assert.match(register, /PNG, JPEG, or WebP; up to 8 MiB, 8,192 px per side, and 20,000,000 pixels each/);
  assert.match(register, /auto-orients, center-crops to a square, resizes, strips metadata/);
  assert.match(register, /the outline must include transparency/);
  assert.match(register, /class="uploadColorPreview"/);
  const detail = renderBotDetail({
    session,
    bot: bot(BOT_ID, 'Twin'),
    isOwner: true,
    canDeprovision: true,
    isAdmin: false,
    role: 'creator',
    connection: null,
  });
  assert.doesNotMatch(detail, /name="displayName"|Maximum 30 characters|\/display-name/);
});

test('admin bot query filters, sorts, and paginates deterministically', () => {
  const bots = Array.from({ length: 30 }, (_, i) =>
    bot(`00000000-0000-4000-8000-${String(i).padStart(12, '0')}`, `Bot ${String(i).padStart(2, '0')}`, i % 2 ? 'owner-odd' : 'owner-even', i),
  );
  const page = queryAdminBots(bots, {}, { sort: 'name', order: 'asc', page: '2', pageSize: '10' });
  assert.equal(page.list.total, 30);
  assert.equal(page.rows.length, 10);
  assert.equal(page.rows[0].displayName, 'Bot 10');
  assert.equal(page.rows.at(-1).displayName, 'Bot 19');

  const filtered = queryAdminBots(bots, {}, { q: 'owner-odd', sort: 'name', order: 'desc', pageSize: '10' });
  assert.equal(filtered.list.total, 15);
  assert.equal(filtered.rows[0].displayName, 'Bot 29');
  assert.equal(filtered.rows.at(-1).displayName, 'Bot 11');

  const html = renderAdminBots({
    session, bots: page.rows, fleetConnections: {}, list: page.list,
  });
  assert.match(html, /aria-label="Bots list controls"/);
  assert.match(html, /Showing 11–20 of 30/);
  assert.match(html, /page=3/);
  const filteredHtml = renderAdminBots({
    session, bots: filtered.rows, fleetConnections: {}, list: filtered.list,
  });
  assert.match(filteredHtml, /q=owner-odd&amp;sort=name&amp;order=desc/);
});

test('admin users aggregate bot counts once, then filter, sort, and paginate', () => {
  const ownerA = '00000000-0000-4000-8000-00000000000a';
  const ownerB = '00000000-0000-4000-8000-00000000000b';
  const bots = [
    bot('a0000000-0000-4000-8000-000000000001', 'A1', ownerA, 3),
    bot('a0000000-0000-4000-8000-000000000002', 'A2', ownerA, 2),
    bot('a0000000-0000-4000-8000-000000000003', 'A3', ownerA, 1),
    bot('b0000000-0000-4000-8000-000000000001', 'B1', ownerB, 1),
  ];
  bots.forEach((b) => {
    b.ownerUpn = b.ownerOid === ownerA ? 'alice@example.com' : 'bob@example.com';
    b.ownerDisplayName = b.ownerOid === ownerA ? 'Alice' : 'Bob';
  });
  const signedIn = Array.from({ length: 25 }, (_, i) => ({
    oid: `viewer-${String(i).padStart(2, '0')}`,
    upn: `viewer-${String(i).padStart(2, '0')}@example.com`,
    name: `Viewer ${String(i).padStart(2, '0')}`,
    lastSeen: i,
    signInCount: i,
  }));
  const built = buildUserList(bots, signedIn, [], [], []);
  assert.equal(built.rows.find((r) => r.oid === ownerA).botCount, 3);
  assert.equal(built.rows.find((r) => r.oid === ownerB).botCount, 1);

  const filtered = queryAdminUsers(built.rows, { signedIn: '0', q: 'alice', sort: 'bots', order: 'desc', pageSize: '10' });
  assert.equal(filtered.list.total, 1);
  assert.equal(filtered.rows[0].botCount, 3);

  const byBotCount = queryAdminUsers(built.rows, { signedIn: '0', sort: 'bots', order: 'desc', pageSize: '10' });
  assert.equal(byBotCount.rows[0].botCount, 3);
  assert.equal(byBotCount.rows[1].botCount, 1);

  const page = queryAdminUsers(built.rows, { signedIn: '0', sort: 'name', order: 'asc', page: '2', pageSize: '10' });
  assert.equal(page.list.total, 27);
  assert.equal(page.rows.length, 10);
  const html = renderUsersList({
    session, rows: filtered.rows, patterns: [], list: filtered.list,
  });
  assert.match(html, /class="table-scroll" role="region" aria-label="Users table" tabindex="0"/);
  assert.match(html, /<table class="dense-admin">/);
  assert.match(html, /<th>User<\/th>\s*<th>Email<\/th>/);
  assert.match(html, /class="list-tools-primary"/);
  assert.match(html, /class="list-tools-secondary"/);
  assert.match(html, /aria-label="Users list controls"/);
  assert.match(html, /title="Filter the Bots list to this owner">3<\/a>/);
  assert.match(html, /Showing 1–1 of 1/);
});
