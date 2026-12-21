// Copyright (c) Microsoft Corporation.
// Licensed under the MIT License.

import { randomUUID } from 'node:crypto';
import { createServer } from 'node:http';
import { mkdir } from 'node:fs/promises';
import { join } from 'node:path';
import { productRequire, productUrl } from './env.mjs';

export async function startLocalPeer(tenantId, relayUrl, runDir, journal = () => {}) {
  const requirePeer = productRequire('twin-peer-service');
  const { generateKeyPair, SignJWT, exportJWK } = requirePeer('jose');
  const { SqlitePeerStore } = await import(productUrl('twin-peer-service', 'dist/sqlite-store.js'));
  const { A2ARelayDeliveryClient } = await import(productUrl('twin-peer-service', 'dist/delivery.js'));
  const { createPeerRuntime } = await import(productUrl('twin-peer-service', 'dist/runtime.js'));

  const relayOid = randomUUID();
  const peerOid = randomUUID();
  const audience = 'api://local-oss-e2e-peer';
  const { privateKey, publicKey } = await generateKeyPair('RS256');
  const jwk = await exportJWK(publicKey);
  jwk.kid = 'local-oss-e2e';

  const mint = (oid, aud) => new SignJWT({ oid, tid: tenantId })
    .setProtectedHeader({ alg: 'RS256', kid: jwk.kid })
    .setIssuer(`https://login.microsoftonline.com/${tenantId}/v2.0`)
    .setAudience(aud)
    .setIssuedAt()
    .setExpirationTime('1h')
    .sign(privateKey);

  const credential = (oid) => {
    let cached;
    return {
      getToken: async (scope) => {
        if (scope !== `${audience}/.default`) {
          throw new Error(`Unexpected local Peer token scope: ${scope}`);
        }
        if (!cached || cached.expiresOnTimestamp < Date.now() + 60_000) {
          cached = { token: await mint(oid, audience), expiresOnTimestamp: Date.now() + 3_600_000 };
        }
        return cached;
      },
    };
  };

  await mkdir(join(runDir, 'peer'), { recursive: true });
  const store = new SqlitePeerStore(join(runDir, 'peer', 'peer.db'));
  const delivery = new class extends A2ARelayDeliveryClient {
    async send(homeRelayUrl, message, routing) {
      const fields = {
        messageId: message.messageId,
        senderBotId: routing.senderBotId,
        targetBotId: routing.targetBotId,
        scopeId: routing.scopeId,
      };
      journal('peer-delivery.started', fields);
      try {
        await super.send(homeRelayUrl, message, routing);
        journal('peer-delivery.accepted', fields);
      } catch (error) {
        journal('peer-delivery.failed', { ...fields, error: String(error) });
        throw error;
      }
    }
  }(credential(peerOid), audience, true);

  const server = createServer();
  await new Promise((resolveListen, reject) => {
    server.once('error', reject);
    server.listen(0, '127.0.0.1', resolveListen);
  });
  const address = server.address();
  if (!address || typeof address === 'string') throw new Error('Peer port unavailable.');
  const url = `http://127.0.0.1:${address.port}`;

  let runtime;
  try {
    runtime = await createPeerRuntime({
      tenantId,
      audience,
      publicUrl: url,
      allowedRelayOids: [relayOid],
      jwksUri: `${url}/keys`,
      allowedRelayOrigins: [relayUrl],
      relayOriginsByOid: { [relayOid]: [relayUrl] },
      legacyRelayOids: [],
      messageTtlMs: 900_000,
      maxMessageChars: 32_000,
      maxAttempts: 3,
      baseRetryMs: 200,
      maxRetryMs: 1000,
      workerBatchSize: 10,
      deliveryLeaseMs: 5000,
      workerIntervalMs: 250,
    }, store, delivery, { allowInsecureRelayUrls: true });
  } catch (error) {
    await new Promise((resolveClose) => server.close(() => resolveClose()));
    store.close();
    throw error;
  }

  server.on('request', (req, res) => {
    if (req.url === '/keys') {
      res.setHeader('Content-Type', 'application/json');
      res.end(JSON.stringify({ keys: [jwk] }));
    } else {
      runtime.app(req, res);
    }
  });
  runtime.start();

  return {
    url,
    relayOid,
    peerOid,
    audience,
    credential: credential(relayOid),
    jwksUri: `${url}/keys`,
    close: async () => {
      runtime.pause();
      await new Promise((resolveClose) => server.close(() => resolveClose()));
      await runtime.stop();
      store.close();
    },
  };
}
