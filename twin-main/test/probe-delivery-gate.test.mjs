// Copyright (c) Microsoft Corporation.
// Licensed under the MIT License.

import test from 'node:test';
import assert from 'node:assert/strict';
import express from 'express';
import { mkdtempSync, realpathSync, rmSync, symlinkSync, writeFileSync } from 'node:fs';
import { tmpdir } from 'node:os';
import { basename, join, resolve } from 'node:path';
import { registerWebRoutes } from '../dist/web/server.js';

function startFixture(t, { enableProbe = false, remoteAddress = null } = {}) {
  const prev = process.env.TWIN_ENABLE_DELIVERY_PROBE;
  if (enableProbe) process.env.TWIN_ENABLE_DELIVERY_PROBE = '1';
  else delete process.env.TWIN_ENABLE_DELIVERY_PROBE;

  const calls = [];
  const app = express();
  app.use(express.json());
  if (remoteAddress) {
    app.use((req, _res, next) => {
      Object.defineProperty(req.socket, 'remoteAddress', { value: remoteAddress, configurable: true });
      next();
    });
  }
  try {
    registerWebRoutes(app, {
      ownerUpn: 'owner@example.test',
      ownerAadId: '11111111-1111-4111-8111-111111111111',
      botAppId: '22222222-2222-4222-8222-222222222222',
      describeRelay: async () => ({ connected: true, details: {} }),
      orchestrator: {
        probeDelivery: async (input) => {
          calls.push(input);
          return { messageId: 'probe-msg-1' };
        },
      },
      conversations: { list: () => [] },
      schedules: { list: () => [] },
    });
  } finally {
    if (prev === undefined) delete process.env.TWIN_ENABLE_DELIVERY_PROBE;
    else process.env.TWIN_ENABLE_DELIVERY_PROBE = prev;
  }

  return new Promise((resolveStart) => {
    const server = app.listen(0, '127.0.0.1', () => {
      t.after(() => new Promise((done) => server.close(done)));
      resolveStart({
        base: `http://127.0.0.1:${server.address().port}`,
        calls,
      });
    });
  });
}

test('POST /api/twin/_probe/send is not mounted by default (returns 404 in production)', async (t) => {
  const { base, calls } = await startFixture(t, { enableProbe: false });
  const res = await fetch(`${base}/api/twin/_probe/send`, {
    method: 'POST',
    headers: { 'content-type': 'application/json' },
    body: JSON.stringify({ conversationId: 'conv-1', shape: 'text', content: 'hi' }),
  });
  assert.equal(res.status, 404);
  assert.equal(calls.length, 0);
});

test('POST /api/twin/_probe/send when explicitly enabled enforces owner gate, shape allowlist, and tmpdir containment', async (t) => {
  const { base, calls } = await startFixture(t, { enableProbe: true });
  const probeDir = mkdtempSync(join(tmpdir(), 'twin-probe-gate-'));
  t.after(() => rmSync(probeDir, { recursive: true, force: true }));
  const validPng = join(probeDir, 'probe.png');
  writeFileSync(validPng, Buffer.from('89504e470d0a1a0a', 'hex'));

  // 1. Invalid shape rejected
  const badShape = await fetch(`${base}/api/twin/_probe/send`, {
    method: 'POST',
    headers: { 'content-type': 'application/json' },
    body: JSON.stringify({ conversationId: 'conv-1', shape: 'exec' }),
  });
  assert.equal(badShape.status, 400);

  // 2. Arbitrary local file outside tmpdir rejected (no arbitrary file read)
  const outsidePath = resolve(import.meta.dirname, '..', 'package.json');
  const outsideRes = await fetch(`${base}/api/twin/_probe/send`, {
    method: 'POST',
    headers: { 'content-type': 'application/json' },
    body: JSON.stringify({ conversationId: 'conv-1', shape: 'image', imagePath: outsidePath }),
  });
  assert.equal(outsideRes.status, 400);
  const outsideBody = await outsideRes.json();
  assert.equal(outsideBody.error, 'INVALID_PROBE_IMAGE_PATH');

  // 3. Traversal outside tmpdir rejected
  const traversalRes = await fetch(`${base}/api/twin/_probe/send`, {
    method: 'POST',
    headers: { 'content-type': 'application/json' },
    body: JSON.stringify({ conversationId: 'conv-1', shape: 'image', imagePath: join(probeDir, '..', '..', '..', 'Windows', 'win.ini') }),
  });
  assert.equal(traversalRes.status, 400);

  // 4. Symlink inside tmpdir pointing outside tmpdir rejected (if symlink creation permitted)
  const escapeLink = join(probeDir, 'escape.png');
  let symlinkCreated = false;
  try {
    symlinkSync(outsidePath, escapeLink);
    symlinkCreated = true;
  } catch {
    // Windows without Developer Mode / SeCreateSymbolicLinkPrivilege may refuse symlink creation.
  }
  if (symlinkCreated) {
    const symlinkRes = await fetch(`${base}/api/twin/_probe/send`, {
      method: 'POST',
      headers: { 'content-type': 'application/json' },
      body: JSON.stringify({ conversationId: 'conv-1', shape: 'image', imagePath: escapeLink }),
    });
    assert.equal(symlinkRes.status, 400);
  }
  assert.equal(calls.length, 0);

  // 5. Directory inside tmpdir rejected
  const dirRes = await fetch(`${base}/api/twin/_probe/send`, {
    method: 'POST',
    headers: { 'content-type': 'application/json' },
    body: JSON.stringify({ conversationId: 'conv-1', shape: 'image', imagePath: probeDir }),
  });
  assert.equal(dirRes.status, 400);

  // 6. Embedded markdown local image path outside tmpdir in `content` rejected for split/complex
  const mdInjectRes = await fetch(`${base}/api/twin/_probe/send`, {
    method: 'POST',
    headers: { 'content-type': 'application/json' },
    body: JSON.stringify({ conversationId: 'conv-1', shape: 'split', content: `![leak](${outsidePath.replace(/\\/g, '/')})` }),
  });
  assert.equal(mdInjectRes.status, 400);
  assert.equal((await mdInjectRes.json()).error, 'INVALID_PROBE_IMAGE_PATH');

  // 6b. Relative embedded markdown local image path rejected for BOTH split and complex
  // even when a matching file exists under os.tmpdir() (prevents tmpdir-vs-cwd mismatch)
  const relInTmp = `${basename(probeDir)}/probe.png`;
  for (const shape of ['split', 'complex']) {
    const relRes = await fetch(`${base}/api/twin/_probe/send`, {
      method: 'POST',
      headers: { 'content-type': 'application/json' },
      body: JSON.stringify({ conversationId: 'conv-1', shape, content: `Before\n\n![rel](${relInTmp})\n\nAfter` }),
    });
    assert.equal(relRes.status, 400, `expected 400 for relative embedded image path in ${shape}`);
    assert.equal((await relRes.json()).error, 'INVALID_PROBE_IMAGE_PATH');
  }
  assert.equal(calls.length, 0);

  // 7. Non-string content rejected
  const nonStrRes = await fetch(`${base}/api/twin/_probe/send`, {
    method: 'POST',
    headers: { 'content-type': 'application/json' },
    body: JSON.stringify({ conversationId: 'conv-1', shape: 'text', content: { type: 'AdaptiveCard' } }),
  });
  assert.equal(nonStrRes.status, 400);

  // 8. UNC path rejected without network access
  const uncRes = await fetch(`${base}/api/twin/_probe/send`, {
    method: 'POST',
    headers: { 'content-type': 'application/json' },
    body: JSON.stringify({ conversationId: 'conv-1', shape: 'image', imagePath: '\\\\attacker.invalid\\share\\leak.png' }),
  });
  assert.equal(uncRes.status, 400);
  assert.equal(calls.length, 0);

  // 9. Valid file inside tmpdir succeeds and forwards canonical path
  const okRes = await fetch(`${base}/api/twin/_probe/send`, {
    method: 'POST',
    headers: { 'content-type': 'application/json' },
    body: JSON.stringify({ conversationId: 'conv-1', shape: 'image', imagePath: validPng }),
  });
  assert.equal(okRes.status, 200);
  assert.equal(calls.length, 1);
  assert.equal(calls[0].imagePath, realpathSync(validPng));
});

test('POST /api/twin/_probe/send rejects non-loopback caller with 403 OWNER_CONSOLE_ONLY', async (t) => {
  const { base, calls } = await startFixture(t, { enableProbe: true, remoteAddress: '192.0.2.10' });
  const res = await fetch(`${base}/api/twin/_probe/send`, {
    method: 'POST',
    headers: { 'content-type': 'application/json' },
    body: JSON.stringify({ conversationId: 'conv-1', shape: 'text', content: 'hi' }),
  });
  assert.equal(res.status, 403);
  const body = await res.json();
  assert.equal(body.error, 'OWNER_CONSOLE_ONLY');
  assert.equal(calls.length, 0);
});
