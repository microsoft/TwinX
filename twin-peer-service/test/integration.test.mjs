// Copyright (c) Microsoft Corporation.
// Licensed under the MIT License.

import assert from 'node:assert/strict';
import { createServer } from 'node:http';
import { after, before, test } from 'node:test';
import {
  Message,
  Role,
} from '@a2a-js/sdk';
import {
  ClientFactory,
  DefaultAgentCardResolver,
  JsonRpcTransportFactory,
} from '@a2a-js/sdk/client';
import {
  SignJWT,
  exportJWK,
  generateKeyPair,
} from 'jose';
import { createAgentCard } from '../dist/a2a-handler.js';
import { createApp } from '../dist/app.js';
import { EntraBearerAuthenticator } from '../dist/auth.js';
import { loadConfig } from '../dist/config.js';
import { A2ARelayDeliveryClient } from '../dist/delivery.js';
import { InMemoryPeerStore } from '../dist/memory-store.js';
import {
  PeerService,
  ROUTING_METADATA,
} from '../dist/peer-service.js';

const tenantId = 'aaaaaaaa-aaaa-4aaa-8aaa-aaaaaaaaaaaa';
const audience = 'api://99999999-9999-4999-8999-999999999999';
const relayOne = '11111111-1111-4111-8111-111111111111';
const relayTwo = '22222222-2222-4222-8222-222222222222';
const botOne = 'aaaaaaaa-1111-4111-8111-111111111111';
const botTwo = 'bbbbbbbb-2222-4222-8222-222222222222';
const legacyRelay = '33333333-3333-4333-8333-333333333333';

let harness;

test('relay directory online metadata accepts old relays and bounds failed reads', async () => {
  let online;
  let status = 200;
  const server = createServer((request, response) => {
    assert.equal(new URL(request.url, 'http://localhost').searchParams.get('scopeId'), 'scope-a');
    if (status === 0) return;
    response.writeHead(status, { 'content-type': 'application/json' });
    response.end(JSON.stringify({ botId: botOne, displayName: 'Bot', online }));
  });
  await new Promise(resolve => server.listen(0, '127.0.0.1', resolve));
  const base = `http://127.0.0.1:${server.address().port}`;
  const client = new A2ARelayDeliveryClient({
    async getToken() { return { token: 'test', expiresOnTimestamp: Date.now() + 60_000 }; },
  }, 'api://relay');
  try {
    for (online of [true, false, null, undefined]) {
      const entry = await client.getDisplayMetadata(base, botOne, 'scope-a');
      assert.deepEqual(entry, { botId: botOne, displayName: 'Bot', online: online ?? null });
    }
    online = 'false';
    await assert.rejects(client.getDisplayMetadata(base, botOne, 'scope-a'), /invalid/);
    status = 503;
    await assert.rejects(client.getDisplayMetadata(base, botOne, 'scope-a'), /503/);
    status = 0;
    const started = Date.now();
    await assert.rejects(client.getDisplayMetadata(base, botOne, 'scope-a'), /timeout|abort/i);
    assert.ok(Date.now() - started < 10_000);
  } finally {
    server.closeAllConnections();
    await new Promise(resolve => server.close(resolve));
  }
});

test('legacy bot ownership migration is origin-bound to the authenticated relay', async () => {
  const store = new InMemoryPeerStore();
  await store.registerBot(legacyRelay, {
    botId: botOne,
    homeRelayUrl: 'https://relay-one.example.test/peer/a2a',
    displayName: 'Legacy bot',
  }, new Date(0).toISOString());
  const service = new PeerService(store, {
    messageTtlMs: 60_000,
    maxMessageChars: 1_000,
    allowedRelayOrigins: [
      'https://relay-one.example.test',
      'https://relay-two.example.test',
    ],
    relayOriginsByOid: {
      [relayOne]: ['https://relay-one.example.test'],
      [relayTwo]: ['https://relay-two.example.test'],
    },
    legacyRelayOids: [legacyRelay],
  });

  await assert.rejects(
    service.registerBot(relayTwo, {
      botId: botOne,
      homeRelayUrl: 'https://relay-one.example.test/peer/a2a',
      displayName: 'Takeover',
    }),
    /not bound to the authenticated relay/,
  );
  const migrated = await service.registerBot(relayOne, {
    botId: botOne,
    homeRelayUrl: 'https://relay-one.example.test/peer/a2a',
    displayName: 'Migrated bot',
  });
  assert.equal(migrated.relayOid, relayOne);
  assert.equal(migrated.createdAt, new Date(0).toISOString());
});

async function listen(server) {
  await new Promise((resolve, reject) => {
    server.once('error', reject);
    server.listen(0, '127.0.0.1', resolve);
  });
  const address = server.address();
  return `http://127.0.0.1:${address.port}`;
}

async function jsonFetch(url, token, options = {}) {
  const headers = new Headers(options.headers);
  if (token) headers.set('authorization', `Bearer ${token}`);
  if (options.body) headers.set('content-type', 'application/json');
  return fetch(url, { ...options, headers });
}

function textMessage(messageId, text = 'hello peer', metadata = undefined) {
  return {
    messageId,
    contextId: '',
    taskId: '',
    role: Role.ROLE_USER,
    parts: [
      {
        content: { $case: 'text', value: text },
        metadata,
        filename: '',
        mediaType: 'text/plain',
      },
    ],
    metadata: undefined,
    extensions: [],
    referenceTaskIds: [],
  };
}

async function register(baseUrl, token, botId, name, capabilityCard, acceptPeerMessages) {
  return jsonFetch(`${baseUrl}/v1/bots/${botId}`, token, {
    method: 'PUT',
    body: JSON.stringify({
      homeRelayUrl: `http://127.0.0.1:9/a2a/${botId}`,
      displayName: name,
      iconUrl: 'https://example.test/icon.png',
      ...(capabilityCard ? { capabilityCard } : {}),
      ...(acceptPeerMessages === undefined ? {} : { acceptPeerMessages }),
    }),
  });
}

async function report(baseUrl, token, botId, scopeId) {
  return jsonFetch(`${baseUrl}/v1/participation`, token, {
    method: 'PUT',
    body: JSON.stringify({ botId, scopeId, active: true }),
  });
}

before(async () => {
  const { privateKey, publicKey } = await generateKeyPair('RS256');
  const publicJwk = await exportJWK(publicKey);
  publicJwk.kid = 'test-key';
  const jwksServer = createServer((_request, response) => {
    response.setHeader('content-type', 'application/json');
    response.end(JSON.stringify({ keys: [publicJwk] }));
  });
  const jwksUrl = `${await listen(jwksServer)}/keys`;
  const store = new InMemoryPeerStore();
  const directoryCalls = [];
  const service = new PeerService(store, {
    messageTtlMs: 10_000,
    maxMessageChars: 64_000,
    allowInsecureRelayUrls: true,
  }, {
    async probeMembership() { return false; },
    async getDisplayMetadataBatch(homeRelayUrl, botIds, scopeId) {
      directoryCalls.push({ homeRelayUrl, botIds, scopeId });
      return botIds.map(botId => ({ botId, online: null }));
    },
  });
  const authenticator = new EntraBearerAuthenticator({
    tenantId,
    audience,
    jwksUri: jwksUrl,
  });
  const card = createAgentCard('http://placeholder.invalid', tenantId);
  const appServer = createApp({
    authenticator,
    service,
    agentCard: card,
  }).listen(0, '127.0.0.1');
  await new Promise((resolve, reject) => {
    appServer.once('listening', resolve);
    appServer.once('error', reject);
  });
  const baseUrl = `http://127.0.0.1:${appServer.address().port}`;
  card.supportedInterfaces[0].url = `${baseUrl}/a2a`;

  const token = async (
    oid,
    tokenAudience = audience,
    issuer = `https://login.microsoftonline.com/${tenantId}/v2.0`,
  ) =>
    new SignJWT({ oid, tid: tenantId })
      .setProtectedHeader({ alg: 'RS256', kid: 'test-key' })
      .setIssuer(issuer)
      .setAudience(tokenAudience)
      .setIssuedAt()
      .setExpirationTime('5m')
      .sign(privateKey);

  harness = {
    baseUrl,
    store,
    directoryCalls,
    token,
    close: async () => {
      await Promise.all([
        new Promise((resolve) => appServer.close(resolve)),
        new Promise((resolve) => jwksServer.close(resolve)),
      ]);
    },
  };
});

after(async () => harness.close());

test('reception HTTP API is home-relay-only and registration cannot reset the preference', async () => {
  const id = 'dddddddd-4444-4444-8444-444444444444';
  const token = await harness.token(relayOne);
  const foreign = await harness.token(relayTwo);
  await register(harness.baseUrl, token, id, 'Reception bot');
  const url = `${harness.baseUrl}/v1/bots/${id}/reception`;
  assert.equal((await jsonFetch(url)).status, 401);
  assert.equal((await jsonFetch(url, foreign)).status, 403);
  assert.deepEqual(await (await jsonFetch(url, token)).json(), { enabled: false });
  await register(harness.baseUrl, token, id, 'Reception renamed');
  assert.deepEqual(await (await jsonFetch(url, token)).json(), { enabled: false });
  await register(harness.baseUrl, token, id, 'Reception initialized', undefined, true);
  assert.deepEqual(await (await jsonFetch(url, token)).json(), { enabled: true });
  const put = (enabled, auth = token) => jsonFetch(url, auth, {
    method: 'PUT', body: JSON.stringify({ enabled }),
  });
  assert.equal((await put(false, foreign)).status, 403);
  assert.equal((await put('false')).status, 400);
  assert.deepEqual(await (await put(false)).json(), { enabled: false });
  await register(harness.baseUrl, token, id, 'Reception renamed again', undefined, true);
  assert.deepEqual(await (await jsonFetch(url, token)).json(), { enabled: false });
  const card = await jsonFetch(`${harness.baseUrl}/v1/bots/${id}/capability-card`, token, {
    method: 'PUT', body: JSON.stringify({
      expectedVersion: 0, capabilities: ['help'], interests: [],
      availability: 'available', published: true,
    }),
  });
  assert.equal(card.status, 200);
  assert.deepEqual(await (await jsonFetch(url, token)).json(), { enabled: false });
  assert.deepEqual(await (await put(true)).json(), { enabled: true });
  await register(harness.baseUrl, token, id, 'Reception final');
  assert.deepEqual(await (await jsonFetch(url, token)).json(), { enabled: true });
});

test('official SDK client discovers the card and receives a Message acknowledgement', async () => {
  const tokenOne = await harness.token(relayOne);
  const tokenTwo = await harness.token(relayTwo);
  assert.equal((await register(harness.baseUrl, tokenOne, botOne, 'Alpha')).status, 200);
  assert.equal((await register(harness.baseUrl, tokenTwo, botTwo, 'Beta', undefined, true)).status, 200);
  assert.equal((await report(harness.baseUrl, tokenOne, botOne, 'scope-a')).status, 204);
  assert.equal((await report(harness.baseUrl, tokenTwo, botTwo, 'scope-a')).status, 204);

  const authenticatedFetch = (input, init = {}) => {
    const headers = new Headers(init.headers);
    headers.set('authorization', `Bearer ${tokenOne}`);
    return fetch(input, { ...init, headers });
  };
  const factory = new ClientFactory({
    transports: [new JsonRpcTransportFactory({ fetchImpl: authenticatedFetch })],
    cardResolver: new DefaultAgentCardResolver({
      fetchImpl: authenticatedFetch,
    }),
  });

  test('shared scope display name is authorized, isolated, persistent, and not overwritten by refresh', async () => {
    let now = Date.parse('2026-10-11T12:00:00.000Z');
    const store = new InMemoryPeerStore();
    const service = new PeerService(store, {
      messageTtlMs: 10_000,
      maxMessageChars: 30_000,
      allowInsecureRelayUrls: true,
      now: () => now,
    }, {
      async getDisplayMetadata(_homeRelayUrl, botId, scopeId) {
        if (
          scopeId === 'scope-shared'
          || botId === botOne && scopeId === 'scope-sibling'
        ) {
          return { botId, displayName: botId === botOne ? 'Alpha' : 'Beta' };
        }
        throw new Error('relay directory query failed with HTTP 403');
      },
      async probeMembership() { return false; },
    });
    await service.registerBot(relayOne, {
      botId: botOne,
      homeRelayUrl: 'http://relay-one.test/peer/a2a',
      displayName: 'Alpha',
    });
    await service.registerBot(relayTwo, {
      botId: botTwo,
      homeRelayUrl: 'http://relay-two.test/peer/a2a',
      displayName: 'Beta',
    });
    await service.reportParticipation(relayOne, { botId: botOne, scopeId: 'scope-shared' });
    await service.reportParticipation(relayTwo, { botId: botTwo, scopeId: 'scope-shared' });
    await service.reportParticipation(relayOne, { botId: botOne, scopeId: 'scope-sibling' });

    const saved = await service.setScopeDisplayName(
      relayOne,
      botOne,
      'scope-shared',
      '  Shared planning room  ',
    );
    assert.equal(saved.displayNameOverride, 'Shared planning room');
    assert.equal(
      (await service.listMemberships(relayTwo, botTwo))
        .find((item) => item.scopeId === 'scope-shared')?.displayNameOverride,
      'Shared planning room',
    );
    assert.equal(
      (await service.listMemberships(relayOne, botOne))
        .find((item) => item.scopeId === 'scope-sibling')?.displayNameOverride,
      undefined,
    );

    // A later participation/metadata refresh cannot replace the manual override.
    now += 10_000;
    await service.reportParticipation(relayTwo, { botId: botTwo, scopeId: 'scope-shared' });
    const restartedService = new PeerService(store, {
      messageTtlMs: 10_000,
      maxMessageChars: 30_000,
      allowInsecureRelayUrls: true,
      now: () => now,
    }, {
      async getDisplayMetadata(_homeRelayUrl, botId) {
        return { botId, displayName: 'Verified bot' };
      },
      async probeMembership() { return false; },
    });
    assert.equal(
      (await restartedService.listMemberships(relayTwo, botTwo))[0].displayNameOverride,
      'Shared planning room',
    );

    await assert.rejects(
      service.setScopeDisplayName(relayTwo, botTwo, 'scope-sibling', 'Not allowed'),
      (error) => error?.status === 403,
    );
    await assert.rejects(
      service.setScopeDisplayName(relayOne, botOne, 'scope-shared', ' '.repeat(4)),
      (error) => error?.status === 400,
    );
    await assert.rejects(
      service.setScopeDisplayName(relayOne, botOne, 'scope-shared', 'x'.repeat(81)),
      (error) => error?.status === 400,
    );
  });

  test('directory uses stored bot metadata without relay fan-out', async () => {
    const store = new InMemoryPeerStore();
    const service = new PeerService(store, {
      messageTtlMs: 10_000,
      maxMessageChars: 30_000,
      allowInsecureRelayUrls: true,
    }, {
      async getDisplayMetadata(_homeRelayUrl, botId) {
        if (botId === botTwo) throw new Error('test metadata callback unavailable');
        return { botId, displayName: 'Alpha from relay' };
      },
      async probeMembership() { return false; },
    });
    await service.registerBot(relayOne, {
      botId: botOne,
      homeRelayUrl: 'http://relay-one.test/peer/a2a',
      displayName: 'Alpha',
    });
    await service.registerBot(relayTwo, {
      botId: botTwo,
      homeRelayUrl: 'http://relay-two.test/peer/a2a',
      displayName: 'Beta',
    });
    await service.reportParticipation(relayOne, { botId: botOne, scopeId: 'scope-failure', active: true });
    await service.reportParticipation(relayTwo, { botId: botTwo, scopeId: 'scope-failure', active: true });
    assert.deepEqual((await service.listPeers(relayOne, botOne, 'scope-failure'))
      .map((peer) => peer.displayName), ['Alpha', 'Beta']);
  });
  const client = await factory.createFromUrl(harness.baseUrl);
  const privateText = 'private-message-content-must-not-be-logged';
  const writes = [];
  const originalWrite = process.stdout.write;
  process.stdout.write = function capture(chunk) {
    writes.push(String(chunk));
    return true;
  };
  let result;
  try {
    result = await client.sendMessage({
      tenant: '',
      message: textMessage('interop-message-1', privateText, {
        'twin.peer.hop': 0,
      }),
      configuration: undefined,
      metadata: {
        [ROUTING_METADATA.senderBotId]: botOne,
        [ROUTING_METADATA.targetBotId]: botTwo,
        [ROUTING_METADATA.scopeId]: 'scope-a',
        [ROUTING_METADATA.requestId]: 'request-interop-1',
      },
    });
  } finally {
    process.stdout.write = originalWrite;
  }

  assert.ok('messageId' in result);
  assert.equal(result.role, Role.ROLE_AGENT);
  assert.equal(result.taskId, '');
  assert.equal(result.parts[0].content.$case, 'text');
  assert.ok(result.parts[0].content.value.includes('interop-message-1'));
  assert.equal(
    Message.toJSON(result).role,
    'ROLE_AGENT',
    'result is the official v1.0 Message shape',
  );
  assert.match(writes.join(''), /"requestId":"request-interop-1"/);
  assert.doesNotMatch(writes.join(''), new RegExp(privateText));

  await assert.rejects(
    client.sendMessage({
      tenant: '',
      message: textMessage('oversized-request-id'),
      configuration: undefined,
      metadata: {
        [ROUTING_METADATA.senderBotId]: botOne,
        [ROUTING_METADATA.targetBotId]: botTwo,
        [ROUTING_METADATA.scopeId]: 'scope-a',
        [ROUTING_METADATA.requestId]: 'r'.repeat(201),
      },
    }),
    /requestId is invalid/,
  );
  assert.equal(await harness.store.getMessage('oversized-request-id'), undefined);
});

test('official A2A Task submit returns immediately and is relay-authorized', async () => {
  const tokenOne = await harness.token(relayOne);
  const tokenTwo = await harness.token(relayTwo);
  assert.equal((await register(harness.baseUrl, tokenOne, botOne, 'Alpha')).status, 200);
  assert.equal((await register(harness.baseUrl, tokenTwo, botTwo, 'Beta', undefined, true)).status, 200);
  assert.equal((await report(harness.baseUrl, tokenOne, botOne, 'scope-a')).status, 204);
  assert.equal((await report(harness.baseUrl, tokenTwo, botTwo, 'scope-a')).status, 204);
  const clientFor = async (token) => {
    const authenticatedFetch = (input, init = {}) => {
      const headers = new Headers(init.headers);
      headers.set('authorization', ['Bearer', token].join(' '));
      return fetch(input, { ...init, headers });
    };
    return new ClientFactory({
      transports: [new JsonRpcTransportFactory({ fetchImpl: authenticatedFetch })],
    }).createFromAgentCard(createAgentCard(harness.baseUrl, tenantId));
  };
  const client = await clientFor(tokenOne);
  const request = {
    tenant: '',
    message: textMessage('task-submission-1', 'Produce a substantive analysis.'),
    configuration: {
      acceptedOutputModes: ['text/plain'],
      taskPushNotificationConfig: undefined,
      historyLength: 10,
      returnImmediately: true,
    },
    metadata: {
      [ROUTING_METADATA.senderBotId]: botOne,
      [ROUTING_METADATA.targetBotId]: botTwo,
      [ROUTING_METADATA.scopeId]: 'scope-a',
      [ROUTING_METADATA.requestId]: 'task-request-1',
    },
  };
  const started = Date.now();
  const task = await client.sendMessage(request);
  assert.ok('id' in task);
  assert.ok(Date.now() - started < 1_000);
  assert.equal(task.status.state, 1);
  assert.equal(task.artifacts.length, 0);
  const duplicate = await client.sendMessage(request);
  assert.equal(duplicate.id, task.id);
  const queried = await client.getTask({
    tenant: '',
    id: task.id,
    historyLength: 10,
  });
  assert.equal(queried.id, task.id);
  assert.equal(queried.status.state, 1);
  const otherRelay = await clientFor(tokenTwo);
  await assert.rejects(
    otherRelay.getTask({ tenant: '', id: task.id, historyLength: 10 }),
    /caller does not own task/,
  );
});

test('bearer audience, ownership, and scope isolate relays', async () => {
  const tokenOne = await harness.token(relayOne);
  const tokenTwo = await harness.token(relayTwo);
  const wrongAudience = await harness.token(relayOne, 'api://wrong');
  const managedIdentityIssuer = await harness.token(
    relayOne,
    audience.slice('api://'.length),
    `https://sts.windows.net/${tenantId}/`,
  );
  const publishedCard = {
    capabilities: ['Sample inventory analysis'],
    interests: ['Supply planning'],
    availability: 'limited',
    version: 3,
    updatedAt: '2026-06-09T12:00:00.000Z',
    publishedAt: '2026-06-09T12:00:00.000Z',
  };
  assert.equal(
    (await register(harness.baseUrl, tokenTwo, botTwo, 'Beta', {
      ...publishedCard,
      capabilities: ['ignored legacy registration payload'],
    })).status,
    200,
  );
  const migrated = await jsonFetch(
    `${harness.baseUrl}/v1/bots/${botTwo}/capability-card/migration`,
    tokenTwo,
    {
      method: 'PUT',
      body: JSON.stringify({ capabilityCard: { ...publishedCard, published: true } }),
    },
  );
  assert.equal(migrated.status, 200);
  assert.equal((await migrated.json()).imported, true);
  const privateRead = await jsonFetch(
    `${harness.baseUrl}/v1/bots/${botTwo}/capability-card`,
    tokenTwo,
  );
  assert.equal(privateRead.status, 200);
  assert.deepEqual((await privateRead.json()).capabilityCard, {
    ...publishedCard,
    published: true,
  });
  assert.equal(
    (await jsonFetch(`${harness.baseUrl}/v1/bots/${botTwo}/capability-card`, tokenOne)).status,
    403,
  );
  const staleWrite = await jsonFetch(
    `${harness.baseUrl}/v1/bots/${botTwo}/capability-card`,
    tokenTwo,
    {
      method: 'PUT',
      body: JSON.stringify({
        expectedVersion: 0,
        capabilities: ['stale overwrite'],
        interests: [],
        availability: 'available',
        published: true,
      }),
    },
  );
  assert.equal(staleWrite.status, 409);

  assert.equal(
    (await register(harness.baseUrl, undefined, botOne, 'No token')).status,
    401,
  );
  assert.equal(
    (await register(harness.baseUrl, wrongAudience, botOne, 'Wrong audience')).status,
    401,
  );
  assert.equal(
    (await register(harness.baseUrl, tokenTwo, botOne, 'Stolen')).status,
    403,
  );
  assert.equal(
    (
      await jsonFetch(
        `${harness.baseUrl}/v1/peers?botId=${botOne}&scopeId=scope-a`,
        managedIdentityIssuer,
      )
    ).status,
    200,
  );
  assert.equal(
    (await report(harness.baseUrl, tokenTwo, botOne, 'scope-a')).status,
    403,
  );

  const directoryReadsBefore = harness.directoryCalls.length;
  const peersResponse = await jsonFetch(
    `${harness.baseUrl}/v1/peers?botId=${botOne}&scopeId=scope-a`,
    tokenOne,
  );
  assert.equal(peersResponse.status, 200);
  const peersBody = await peersResponse.json();
  assert.deepEqual(
    peersBody.peers.map((peer) => Object.keys(peer).sort()),
    [
      ['acceptPeerMessages', 'botId', 'displayName', 'iconUrl', 'online'],
      ['acceptPeerMessages', 'botId', 'capabilityCard', 'displayName', 'iconUrl', 'online'],
    ],
  );
  assert.deepEqual(peersBody.peers[1].capabilityCard, publishedCard);
  assert.deepEqual(
    peersBody.peers.map((peer) => peer.displayName),
    ['Alpha', 'Beta'],
  );
  assert.equal(harness.directoryCalls.length, directoryReadsBefore);
  const presenceResponse = await jsonFetch(
    `${harness.baseUrl}/v1/peers?botId=${botOne}&scopeId=scope-a&includePresence=true`, tokenOne,
  );
  assert.equal(presenceResponse.status, 200);
  assert.equal(harness.directoryCalls.length, directoryReadsBefore + 1, 'same origin despite distinct relay paths');
  assert.equal((await jsonFetch(
    `${harness.baseUrl}/v1/peers?botId=${botOne}&scopeId=scope-a&includePresence=1`, tokenOne,
  )).status, 400);
  assert.ok(peersBody.peers.every(peer => peer.online === null));
  assert.ok(!JSON.stringify(peersBody).includes(relayOne));
  assert.ok(!JSON.stringify(peersBody).includes('/a2a/'));

  assert.equal(
    (await register(harness.baseUrl, tokenTwo, botTwo, 'Beta renamed', {
      ...publishedCard,
      capabilities: ['must not overwrite'],
    })).status,
    200,
  );
  const afterRegistration = await jsonFetch(
    `${harness.baseUrl}/v1/bots/${botTwo}/capability-card`,
    tokenTwo,
  );
  assert.deepEqual((await afterRegistration.json()).capabilityCard, {
    ...publishedCard,
    published: true,
  });

  const withdrawn = await jsonFetch(
    `${harness.baseUrl}/v1/bots/${botTwo}/capability-card`,
    tokenTwo,
    {
      method: 'PUT',
      body: JSON.stringify({
        expectedVersion: 3,
        capabilities: ['Private draft capability'],
        interests: ['Private draft interest'],
        availability: 'unavailable',
        published: false,
      }),
    },
  );
  assert.equal(withdrawn.status, 200);
  assert.equal((await withdrawn.json()).capabilityCard.version, 4);
  const peersAfterWithdrawal = await jsonFetch(
    `${harness.baseUrl}/v1/peers?botId=${botOne}&scopeId=scope-a`,
    tokenOne,
  );
  const withdrawnPeer = (await peersAfterWithdrawal.json()).peers
    .find((peer) => peer.botId === botTwo);
  assert.ok(withdrawnPeer);
  assert.equal(withdrawnPeer.capabilityCard, undefined);
  assert.ok(!JSON.stringify(withdrawnPeer).includes('Private draft'));

  const memberships = await jsonFetch(
    `${harness.baseUrl}/v1/bots/${botTwo}/memberships`,
    tokenTwo,
  );
  assert.equal(memberships.status, 200);
  assert.ok((await memberships.json()).memberships.some((item) => item.scopeId === 'scope-a'));
  assert.equal(
    (await jsonFetch(`${harness.baseUrl}/v1/bots/${botTwo}/memberships`, tokenOne)).status,
    403,
    'another relay cannot inspect a bot membership list',
  );

  const tokenTwoFetch = (input, init = {}) => {
    const headers = new Headers(init.headers);
    headers.set('authorization', `Bearer ${tokenTwo}`);
    return fetch(input, { ...init, headers });
  };
  const client = await new ClientFactory({
    transports: [new JsonRpcTransportFactory({ fetchImpl: tokenTwoFetch })],
  }).createFromAgentCard(createAgentCard(harness.baseUrl, tenantId));
  await assert.rejects(
    client.sendMessage({
      tenant: '',
      message: textMessage('ownership-rejected'),
      configuration: undefined,
      metadata: {
        [ROUTING_METADATA.senderBotId]: botOne,
        [ROUTING_METADATA.targetBotId]: botTwo,
        [ROUTING_METADATA.scopeId]: 'scope-a',
      },
    }),
    /caller does not own bot/,
  );
  assert.equal(await harness.store.getMessage('ownership-rejected'), undefined);
});

test('stable messageId is idempotent and conflicting reuse is rejected', async () => {
  const tokenOne = await harness.token(relayOne);
  const authFetch = (input, init = {}) => {
    const headers = new Headers(init.headers);
    headers.set('authorization', `Bearer ${tokenOne}`);
    return fetch(input, { ...init, headers });
  };
  const client = await new ClientFactory({
    transports: [new JsonRpcTransportFactory({ fetchImpl: authFetch })],
  }).createFromAgentCard(createAgentCard(harness.baseUrl, tenantId));
  const request = {
    tenant: '',
    message: textMessage('dedup-message-1'),
    configuration: undefined,
    metadata: {
      [ROUTING_METADATA.senderBotId]: botOne,
      [ROUTING_METADATA.targetBotId]: botTwo,
      [ROUTING_METADATA.scopeId]: 'scope-a',
    },
  };
  const first = await client.sendMessage(request);
  const second = await client.sendMessage(request);
  assert.equal(first.messageId, second.messageId);
  assert.equal(first.contextId, second.contextId);

  await assert.rejects(
    client.sendMessage({
      ...request,
      message: textMessage('dedup-message-1', 'different content'),
    }),
    /messageId was already used/,
  );
});

test('peer-to-relay delivery mints the configured audience token and uses A2A Message send', async () => {
  const tokenOne = await harness.token(relayOne);
  const requestedScopes = [];
  const delivery = new A2ARelayDeliveryClient(
    {
      async getToken(scope) {
        requestedScopes.push(scope);
        return {
          token: tokenOne,
          expiresOnTimestamp: Date.now() + 300_000,
        };
      },
    },
    'api://relay-audience',
  );

  await delivery.send(
    `${harness.baseUrl}/a2a`,
    textMessage('outbound-sdk-message'),
    {
      senderBotId: botOne,
      targetBotId: botTwo,
      scopeId: 'scope-a',
    },
  );

  assert.deepEqual(requestedScopes, ['api://relay-audience/.default']);
  assert.equal(
    (await harness.store.getMessage('outbound-sdk-message')).messageId,
    'outbound-sdk-message',
  );
});

test('PEER_MAX_MESSAGE_CHARS defaults to 64,000, accepts 28,000-char CJK messages over HTTP, and reports exact over-limit lengths', async () => {
  const cfg = loadConfig({
    PEER_PUBLIC_URL: 'https://peer.example.test',
    PEER_AAD_TENANT_ID: tenantId,
    PEER_AAD_AUDIENCE: audience,
    PEER_ALLOWED_RELAY_OIDS: relayOne,
    PEER_ALLOWED_RELAY_ORIGINS: 'https://relay.example.test',
    PEER_TABLES_ENDPOINT: 'https://account.table.core.windows.net',
    PEER_TABLE_PREFIX: 'TwinPeerTest',
    PEER_RELAY_AUDIENCE: 'api://relay-audience',
  });
  assert.equal(cfg.maxMessageChars, 64_000);

  const tokenOne = await harness.token(relayOne);
  const authFetch = (input, init = {}) => {
    const headers = new Headers(init.headers);
    headers.set('authorization', `Bearer ${tokenOne}`);
    return fetch(input, { ...init, headers });
  };
  const client = await new ClientFactory({
    transports: [new JsonRpcTransportFactory({ fetchImpl: authFetch })],
  }).createFromAgentCard(createAgentCard(harness.baseUrl, tenantId));

  // 28,000 CJK chars is ~84 KB in UTF-8 JSON (exceeds old 64kb Express limit and old 30,000 default).
  const largeCjk = '界'.repeat(28_000);
  const ack = await client.sendMessage({
    tenant: '',
    message: textMessage('large-cjk-message-1', largeCjk),
    configuration: undefined,
    metadata: {
      [ROUTING_METADATA.senderBotId]: botOne,
      [ROUTING_METADATA.targetBotId]: botTwo,
      [ROUTING_METADATA.scopeId]: 'scope-a',
    },
  });
  assert.equal(ack.role, Role.ROLE_AGENT);
  const stored = await harness.store.getMessage('large-cjk-message-1');
  assert.ok(stored && stored.payloadJson.length > 28_000);

  // Over-limit immediate message and task report actual vs. maximum length.
  const oversizedText = 'x'.repeat(64_000);
  await assert.rejects(
    client.sendMessage({
      tenant: '',
      message: textMessage('oversized-message-1', oversizedText),
      configuration: undefined,
      metadata: {
        [ROUTING_METADATA.senderBotId]: botOne,
        [ROUTING_METADATA.targetBotId]: botTwo,
        [ROUTING_METADATA.scopeId]: 'scope-a',
      },
    }),
    /message exceeds the 64000-character limit \(got \d+ characters\)/,
  );
  await assert.rejects(
    client.sendMessage({
      tenant: '',
      message: textMessage('oversized-task-1', oversizedText),
      configuration: { returnImmediately: true, acceptedOutputModes: [], historyLength: 0, blocking: false },
      metadata: {
        [ROUTING_METADATA.senderBotId]: botOne,
        [ROUTING_METADATA.targetBotId]: botTwo,
        [ROUTING_METADATA.scopeId]: 'scope-a',
      },
    }),
    /task message exceeds the 64000-character limit \(got \d+ characters\)/,
  );
});

test('immediate message carries twin.peer.teamsMessageId, rejects invalid values, and ignores teamsMessageId drift on duplicate retries', async (t) => {
  const { PeerService } = await import('../dist/peer-service.js');
  const { InMemoryPeerStore } = await import('../dist/memory-store.js');
  const { RetryWorker } = await import('../dist/retry-worker.js');
  const store = new InMemoryPeerStore();
  const delivered = [];
  const delivery = {
    async send(homeRelayUrl, message, route) {
      delivered.push({ homeRelayUrl, message, route });
    },
  };
  const service = new PeerService(store, {
    messageTtlMs: 60_000,
    maxMessageChars: 64_000,
    allowInsecureRelayUrls: true,
    now: () => 1_000,
  }, delivery);
  const botOne = 'aaaaaaaa-1111-4111-8111-111111111111';
  const botTwo = 'bbbbbbbb-2222-4222-8222-222222222222';
  const relayOid = '11111111-1111-4111-8111-111111111111';
  await service.registerBot(relayOid, { botId: botOne, homeRelayUrl: 'http://relay-1.test/peer/a2a', displayName: 'One', acceptPeerMessages: true });
  await service.registerBot(relayOid, { botId: botTwo, homeRelayUrl: 'http://relay-2.test/peer/a2a', displayName: 'Two', acceptPeerMessages: true });
  await service.reportParticipation(relayOid, { botId: botOne, scopeId: '19:chat@thread.v2', active: true });
  await service.reportParticipation(relayOid, { botId: botTwo, scopeId: '19:chat@thread.v2', active: true });

  const makeReq = (messageId, text, teamsMessageId) => ({
    tenant: '',
    message: {
      messageId,
      contextId: 'ctx-1',
      taskId: '',
      role: Role.ROLE_USER,
      parts: [{ content: { $case: 'text', value: text }, metadata: undefined, filename: '', mediaType: 'text/plain' }],
      metadata: teamsMessageId === undefined ? undefined : { 'twin.peer.teamsMessageId': teamsMessageId },
      extensions: [],
      referenceTaskIds: [],
    },
    configuration: undefined,
    metadata: {
      [ROUTING_METADATA.senderBotId]: botOne,
      [ROUTING_METADATA.targetBotId]: botTwo,
      [ROUTING_METADATA.scopeId]: '19:chat@thread.v2',
    },
  });

  // Invalid values are rejected with HTTP 400.
  for (const bad of ['', 'has space', 'bad\nid', 'x'.repeat(513), 123]) {
    await assert.rejects(
      service.acceptMessage(relayOid, makeReq(`bad-${String(bad).slice(0, 6)}`, 'hi', bad)),
      (err) => err?.status === 400 && /twin\.peer\.teamsMessageId is invalid/.test(err.message),
    );
  }

  // Valid teamsMessageId is accepted, persisted, and forwarded on retry delivery.
  const firstAck = await service.acceptMessage(relayOid, makeReq('msg-teams-1', 'Can you review the guide?', '1798039197508'));
  assert.ok(firstAck.messageId);

  // Duplicate retry with same messageId + same text but different teamsMessageId (or omitted) is idempotent, NOT 409.
  const dupDiffId = await service.acceptMessage(relayOid, makeReq('msg-teams-1', 'Can you review the guide?', '1798039199999'));
  assert.equal(dupDiffId.messageId, firstAck.messageId);
  const dupOmitted = await service.acceptMessage(relayOid, makeReq('msg-teams-1', 'Can you review the guide?', undefined));
  assert.equal(dupOmitted.messageId, firstAck.messageId);

  // Same messageId with DIFFERENT text still conflicts with 409.
  await assert.rejects(
    service.acceptMessage(relayOid, makeReq('msg-teams-1', 'Different text', '1798039197508')),
    (err) => err?.status === 409,
  );

  const worker = new RetryWorker(store, delivery, {
    maxAttempts: 3, baseRetryMs: 100, maxRetryMs: 1000, batchSize: 10, leaseMs: 10_000, intervalMs: 60_000, now: () => 1_000,
  });
  await worker.tick();
  assert.equal(delivered.length, 1);
  assert.equal(delivered[0].message.metadata?.['twin.peer.teamsMessageId'], '1798039197508');
  void t;
});

test('Peer service emits standard security headers across health, API, auth error, and 404 responses', async () => {
  const expectedCsp = "default-src 'none'; base-uri 'none'; form-action 'none'; frame-ancestors 'none'";
  const tokenOne = await harness.token(relayOne);
  const responses = [
    await fetch(`${harness.baseUrl}/healthz`),
    await fetch(`${harness.baseUrl}/v1/peers?botId=${botOne}&scopeId=scope-a`),
    await fetch(`${harness.baseUrl}/v1/peers?botId=${botOne}&scopeId=scope-a`, {
      headers: { authorization: `Bearer ${tokenOne}` },
    }),
    await fetch(`${harness.baseUrl}/v1/unknown-route`, {
      headers: { authorization: `Bearer ${tokenOne}` },
    }),
  ];
  assert.deepEqual(responses.map((r) => r.status), [200, 401, 200, 404]);
  for (const res of responses) {
    assert.equal(res.headers.get('strict-transport-security'), 'max-age=31536000', res.url);
    assert.equal(res.headers.get('x-content-type-options'), 'nosniff', res.url);
    assert.match(res.headers.get('cache-control') ?? '', /\bno-store\b/, res.url);
    assert.equal(res.headers.get('content-security-policy'), expectedCsp, res.url);
    assert.equal(res.headers.get('x-powered-by'), null, res.url);
  }
});
