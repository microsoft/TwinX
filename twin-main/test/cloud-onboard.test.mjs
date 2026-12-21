// Copyright (c) Microsoft Corporation.
// Licensed under the MIT License.

import assert from 'node:assert/strict';
import { createServer } from 'node:http';
import test from 'node:test';

import {
  listInstances,
  resolveBootstrapBase,
  resolvePortalScope,
  BOOTSTRAP_ENV,
  PORTAL_SCOPE_ENV,
} from '../dist/cloud-onboard.js';
import {
  clearAzureCliTokenCache,
  createAzureCliCredential,
  getAzureCliToken,
} from '../dist/auth/azure-cli-path.js';
import { pngToIco } from '../dist/desktop-shortcut.js';

function startServer(handler) {
  return new Promise(resolve => {
    const server = createServer(handler);
    server.listen(0, '127.0.0.1', () => {
      resolve({ server, base: `http://127.0.0.1:${server.address().port}` });
    });
  });
}

function fakePng(width, height) {
  const png = Buffer.alloc(24);
  Buffer.from([0x89, 0x50, 0x4e, 0x47, 0x0d, 0x0a, 0x1a, 0x0a]).copy(png, 0);
  png.writeUInt32BE(width, 16);
  png.writeUInt32BE(height, 20);
  return png;
}

test('bootstrap base and portal scope require explicit env vars and normalize origins', async () => {
  await assert.rejects(
    resolveBootstrapBase({}),
    /TWIN_RELAY_BOOTSTRAP_URL/,
  );
  assert.throws(
    () => resolvePortalScope({}),
    /TWIN_PORTAL_SCOPE/,
  );

  assert.equal(
    await resolveBootstrapBase({
      [BOOTSTRAP_ENV]: 'https://my-twin-relay.azurewebsites.net/portal/bots',
    }),
    'https://my-twin-relay.azurewebsites.net',
  );
  assert.equal(
    resolvePortalScope({
      [PORTAL_SCOPE_ENV]: '  api://11111111-2222-3333-4444-555555555555/.default  ',
    }),
    'api://11111111-2222-3333-4444-555555555555/.default',
  );
});

test('console static scripts have no hardcoded relay hostname', async () => {
  const { readFileSync } = await import('node:fs');
  for (const file of ['app.js', 'external-links.js']) {
    const src = readFileSync(new URL(`../src/web/static/${file}`, import.meta.url), 'utf8');
    assert.doesNotMatch(src, /aka\.ms\/twinbot/i, `${file} must not hardcode internal shortlinks`);
  }
});

test('401 from portal invalidates the cached token for the overridden TWIN_PORTAL_SCOPE', async () => {
  const previous = process.env[PORTAL_SCOPE_ENV];
  const customScope = 'api://11111111-2222-3333-4444-555555555555/.default';
  process.env[PORTAL_SCOPE_ENV] = customScope;
  clearAzureCliTokenCache();

  let tokenCalls = 0;
  const credential = createAzureCliCredential(undefined, {
    platform: 'linux',
    fallbackCredential: {
      async getToken() {
        tokenCalls += 1;
        return {
          token: `tok-${tokenCalls}`,
          expiresOnTimestamp: Date.now() + 30 * 60_000,
        };
      },
    },
  });

  const { server, base } = await startServer((_req, res) => {
    res.statusCode = 401;
    res.end('unauthorized');
  });

  try {
    const first = await getAzureCliToken(credential, customScope);
    assert.equal(first?.token, 'tok-1');
    const cached = await getAzureCliToken(credential, customScope);
    assert.equal(cached?.token, 'tok-1');
    assert.equal(tokenCalls, 1);

    // listInstances invokes portalJson; a 401 must evict customScope (not default PORTAL_SCOPE).
    await listInstances(base, 'tok-1');

    const refreshed = await getAzureCliToken(credential, customScope);
    assert.equal(refreshed?.token, 'tok-2');
    assert.equal(tokenCalls, 2);
  } finally {
    server.close();
    clearAzureCliTokenCache();
    if (previous === undefined) delete process.env[PORTAL_SCOPE_ENV];
    else process.env[PORTAL_SCOPE_ENV] = previous;
  }
});

test('the instance catalog is returned when the relay publishes one', async () => {
  const { server, base } = await startServer((req, res) => {
    assert.equal(req.url, '/portal/api/instances');
    assert.equal(req.headers.authorization, 'Bearer tok');
    res.setHeader('content-type', 'application/json');
    res.end(JSON.stringify({
      instances: [
        { instanceId: '0', baseUrl: 'https://relay-0.example' },
        { instanceId: '1', baseUrl: 'https://relay-1.example' },
      ],
    }));
  });
  try {
    assert.deepEqual(await listInstances(base, 'tok'), [
      { instanceId: '0', baseUrl: 'https://relay-0.example' },
      { instanceId: '1', baseUrl: 'https://relay-1.example' },
    ]);
  } finally {
    server.close();
  }
});

test('an older relay without the catalog endpoint still yields itself', async () => {
  const { server, base } = await startServer((_req, res) => {
    res.statusCode = 404;
    res.end('not found');
  });
  try {
    assert.deepEqual(await listInstances(base, 'tok'), [{ instanceId: 'self', baseUrl: base }]);
  } finally {
    server.close();
  }
});

test('an empty catalog falls back to the bootstrap relay rather than querying nothing', async () => {
  const { server, base } = await startServer((_req, res) => {
    res.setHeader('content-type', 'application/json');
    res.end(JSON.stringify({ instances: [] }));
  });
  try {
    assert.deepEqual(await listInstances(base, 'tok'), [{ instanceId: 'self', baseUrl: base }]);
  } finally {
    server.close();
  }
});

test('pngToIco wraps the PNG without re-encoding it', () => {
  const png = fakePng(192, 192);
  const ico = pngToIco(png);
  assert.equal(ico.readUInt16LE(0), 0);
  assert.equal(ico.readUInt16LE(2), 1, 'type must be icon');
  assert.equal(ico.readUInt16LE(4), 1, 'one image');
  assert.equal(ico.readUInt8(6), 192);
  assert.equal(ico.readUInt8(7), 192);
  assert.equal(ico.readUInt32LE(14), png.length, 'declared size must match the PNG');
  assert.equal(ico.readUInt32LE(18), 22, 'payload offset follows the 22-byte header');
  assert.ok(ico.subarray(22).equals(png), 'PNG bytes are copied verbatim');
});

test('a 256px icon is encoded as the sentinel 0, per the ICO format', () => {
  const ico = pngToIco(fakePng(256, 256));
  assert.equal(ico.readUInt8(6), 0);
  assert.equal(ico.readUInt8(7), 0);
});

test('pngToIco rejects input that is not a PNG', () => {
  assert.throws(() => pngToIco(Buffer.alloc(64)), /not a PNG/);
});

test('resolveTrustedRelayBase accepts only discovered relay origins and blocks SSRF targets', async () => {
  const { resolveTrustedRelayBase } = await import('../dist/cloud-onboard.js');
  const opts = {
    bootstrapBase: 'https://relay-0.example.com',
    instances: [
      { baseUrl: 'https://relay-0.example.com' },
      { baseUrl: 'https://relay-1.example.com' },
    ],
  };
  assert.equal(
    await resolveTrustedRelayBase('https://relay-1.example.com/portal', 'tok', opts),
    'https://relay-1.example.com',
  );
  for (const host of [
    '168.63.129.16',
    '169.254.169.254',
    '0.0.0.0',
    '127.0.200.8',
    '0177.0.23.19',
    '2130706433',
    '0x7f.00331.0246.174',
    '172.16.0.99',
    '192.0.0.66',
    '192.0.2.77',
    '192.88.99.36',
    '192.168.0.101',
    '25.0.1.2',
    '100.64.0.123',
    '198.51.100.52',
    '203.0.113.189',
    '224.0.1.2',
    '240.0.1.2',
    '255.255.255.255',
    '[::1]',
    '[fc00::]',
    'localhost',
    'imds.michaelhendrickx.com',
  ]) {
    await assert.rejects(
      resolveTrustedRelayBase(`https://${host}`, 'tok', opts),
      /untrusted relay origin|invalid relayBaseUrl/i,
      `must reject ${host}`,
    );
  }
});

test('downloadBundle rejects non-UUID botAppId before fetching', async () => {
  const { downloadBundle } = await import('../dist/cloud-onboard.js');
  await assert.rejects(
    downloadBundle('https://relay-0.example.com', '../../evil'),
    /invalid botAppId/,
  );
});

test('resolveOpenInEditorPath enforces strict directory containment without shell metacharacter bypass', async () => {
  const { resolveOpenInEditorPath } = await import('../dist/web/server.js');
  const { mkdtempSync, mkdirSync, writeFileSync, rmSync } = await import('node:fs');
  const { tmpdir } = await import('node:os');
  const { join } = await import('node:path');
  const tmp = mkdtempSync(join(tmpdir(), 'twin-editor-path-'));
  try {
    const agents = join(tmp, 'agents');
    const sibling = join(tmp, 'agents-evil');
    mkdirSync(agents);
    mkdirSync(sibling);
    const valid = join(agents, 'main.md');
    const escaped = join(sibling, 'pwn.md');
    writeFileSync(valid, '# ok');
    writeFileSync(escaped, '# nope');
    assert.ok(resolveOpenInEditorPath(valid, agents));
    assert.equal(resolveOpenInEditorPath(escaped, agents), null, 'sibling prefix must be rejected');
    assert.equal(resolveOpenInEditorPath(join(agents, '..', 'agents-evil', 'pwn.md'), agents), null);
    assert.equal(resolveOpenInEditorPath(`${valid}\n& calc`, agents), null);
  } finally {
    rmSync(tmp, { recursive: true, force: true });
  }
});
