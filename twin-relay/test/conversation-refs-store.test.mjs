// Copyright (c) Microsoft Corporation.
// Licensed under the MIT License.

import assert from 'node:assert/strict';
import { mkdtemp, rm, writeFile } from 'node:fs/promises';
import { join } from 'node:path';
import test from 'node:test';

import {
  JsonConversationRefsStore,
  TableConversationRefsStore,
  refCacheKey,
} from '../dist/relay/refs-store.js';
import { getConversationRef, state } from '../dist/relay/state.js';
import { handleOutbound } from '../dist/relay/outbound.js';

class FakeTableClient {
  rows = new Map();
  submissions = 0;
  failSubmission = 0;
  singleUpserts = 0;
  upsertGates = [];

  key(partitionKey, rowKey) {
    return `${partitionKey}\0${rowKey}`;
  }

  async *listEntities(options = {}) {
    const partitionKey = /PartitionKey eq '([^']+)'/.exec(options.queryOptions?.filter ?? '')?.[1];
    for (const row of this.rows.values()) {
      if (!partitionKey || row.partitionKey === partitionKey) yield structuredClone(row);
    }
  }

  async getEntity(partitionKey, rowKey) {
    const row = this.rows.get(this.key(partitionKey, rowKey));
    if (!row) throw Object.assign(new Error('not found'), { statusCode: 404 });
    return structuredClone(row);
  }

  async upsertEntity(entity) {
    this.singleUpserts++;
    const gate = this.upsertGates.shift();
    if (gate) await gate;
    this.rows.set(this.key(entity.partitionKey, entity.rowKey), structuredClone(entity));
  }

  async submitTransaction(actions) {
    this.submissions++;
    if (this.submissions === this.failSubmission) throw new Error('injected batch failure');
    for (const [, entity] of actions) {
      this.rows.set(this.key(entity.partitionKey, entity.rowKey), structuredClone(entity));
    }
  }
}

function ref(id, serviceUrl = 'https://smba.trafficmanager.net/amer/') {
  return {
    channelId: 'msteams',
    serviceUrl,
    conversation: { id },
    agent: { id: 'bot' },
  };
}

test('personal session references survive reload and send to the exact originating session', async (t) => {
  const dir = await mkdtemp(join(process.cwd(), '.test-personal-sessions-'));
  t.after(() => rm(dir, { recursive: true, force: true }));
  const client = new FakeTableClient();
  const path = join(dir, 'missing.json');
  const store = new TableConversationRefsStore(client, path);
  await store.load();
  const ids = ['a:legacy-personal', 'a:opaque/session+one=', 'a:opaque;messageid=session-two'];
  for (const id of ids) {
    await store.upsert('bot-a', id, { ...ref(id), user: { id: 'same-user' } });
  }
  state.conversationRefs = (await new TableConversationRefsStore(client, path).load()).refs;
  const targets = [];
  const results = [];
  const adapter = {
    async continueConversation(botId, reference, handler) {
      assert.equal(botId, 'bot-a');
      targets.push(reference.conversation.id);
      await handler({ sendActivity: async () => ({ id: `reply-${targets.length}` }) });
    },
  };
  for (const [i, id] of ids.entries()) {
    await handleOutbound(
      { emit: (_event, result) => results.push(result) },
      { adapters: new Map([['bot-a', adapter]]) },
      { getByBotAppId: () => ({ botAppId: 'bot-a' }) },
      'bot-a',
      { requestId: `request-${i}`, conversationId: id, activity: { type: 'message', text: 'Follow-up' } },
    );
  }
  assert.deepEqual(targets, ids);
  assert.ok(results.every(r => r.messageId && !r.error));
});

test('Table refs migration retries partial batches and never rereads JSON after its marker', async (t) => {
  const dir = await mkdtemp(join(process.cwd(), '.test-refs-table-'));
  t.after(() => rm(dir, { recursive: true, force: true }));
  const legacyPath = join(dir, 'twin-refs.json');
  const legacy = Object.fromEntries(Array.from({ length: 60 }, (_, i) => {
    const id = `conversation/${i}`;
    return [id, ref(id)];
  }));
  await writeFile(legacyPath, JSON.stringify(legacy));

  const client = new FakeTableClient();
  const first = new TableConversationRefsStore(client, legacyPath);
  await first.upsert('bot-a', 'conversation/0', ref('conversation/0', 'https://new.example/'));
  client.failSubmission = 2;
  await assert.rejects(() => first.load(), /injected batch failure/);

  const reopened = new TableConversationRefsStore(client, legacyPath);
  const loaded = await reopened.load();
  assert.equal(loaded.refs.size, 61);
  assert.equal(loaded.imported, 10);
  state.conversationRefs = loaded.refs;
  assert.equal(getConversationRef('bot-a', 'conversation/0').serviceUrl, 'https://new.example/');
  assert.equal(getConversationRef('bot-b', 'conversation/0').serviceUrl, ref('conversation/0').serviceUrl);

  await writeFile(legacyPath, '{corrupt');
  const afterMarker = await reopened.load();
  assert.equal(afterMarker.refs.size, 61);
  assert.equal(afterMarker.imported, 0);

  client.singleUpserts = 0;
  await reopened.upsert('bot-a', 'new/conversation', ref('new/conversation'));
  assert.equal(client.singleUpserts, 1);
  assert.equal((await reopened.load()).refs.size, 62);

  let releaseFirst;
  client.upsertGates.push(new Promise((resolve) => { releaseFirst = resolve; }));
  const older = reopened.upsert('bot-a', 'ordered', ref('ordered', 'https://older.example/'));
  const newer = reopened.upsert('bot-a', 'ordered', ref('ordered', 'https://newer.example/'));
  releaseFirst();
  await Promise.all([older, newer]);
  assert.equal(
    (await reopened.load()).refs.get(refCacheKey('bot-a', 'ordered')).serviceUrl,
    'https://newer.example/',
  );
});

test('local JSON refs remain durable outside Azure Table mode', async (t) => {
  const dir = await mkdtemp(join(process.cwd(), '.test-refs-json-'));
  t.after(() => rm(dir, { recursive: true, force: true }));
  const path = join(dir, 'twin-refs.json');
  const first = new JsonConversationRefsStore(path);
  await first.load();
  await first.upsert('bot', 'conversation', ref('conversation'));

  const reopened = new JsonConversationRefsStore(path);
  assert.deepEqual(
    (await reopened.load()).refs.get(refCacheKey('bot', 'conversation')),
    ref('conversation'),
  );
});

test('local ref update order survives reload without adding timestamp fields', async t => {
  const dir = await mkdtemp(join(process.cwd(), '.test-owner-recency-'));
  t.after(() => rm(dir, { recursive: true, force: true }));
  const fresh = {
    ...ref('a:default'), conversation: { id: 'a:default', conversationType: 'personal', tenantId: 'tenant' },
    user: { aadObjectId: 'owner' },
  };
  for (const store of [new JsonConversationRefsStore(join(dir, 'refs.json'))]) {
    await store.load();
    await store.upsert('bot', 'a:default', fresh);
    await store.upsert('bot', 'a:second', ref('a:second'));
    await store.upsert('bot', 'a:default', fresh);
    const loaded = await store.load();
    assert.equal([...loaded.refs.keys()].at(-1), refCacheKey('bot', 'a:default'));
    assert.deepEqual(loaded.refs.get(refCacheKey('bot', 'a:default')), fresh);
  }
});
test('Table refs preserve the complete ConversationReference value unchanged', async (t) => {
  const dir = await mkdtemp(join(process.cwd(), '.test-refs-shape-'));
  t.after(() => rm(dir, { recursive: true, force: true }));
  const client = new FakeTableClient();
  const store = new TableConversationRefsStore(client, join(dir, 'missing.json'));
  await store.load();
  const original = {
    activityId: 'activity-1',
    user: { id: 'user-1', name: 'User', aadObjectId: 'user-aad' },
    agent: { id: 'agent-1', name: 'Twin', aadObjectId: 'agent-aad' },
    conversation: {
      id: 'conversation-1',
      name: 'Group',
      conversationType: 'groupChat',
      tenantId: 'tenant-1',
    },
    channelId: 'msteams',
    locale: 'en-US',
    serviceUrl: 'https://smba.example/',
    memberContext: {
      botAppId: 'bot-a', conversationId: 'conversation-1', tenantId: 'tenant-1',
      scope: 'team', teamId: '19:team', channelId: '19:channel',
    },
  };

  await store.upsert('bot-a', 'conversation-1', original);
  assert.deepEqual(
    (await store.load()).refs.get(refCacheKey('bot-a', 'conversation-1')),
    original,
  );
});

test('JSON refs retain legacy send fallback while persisting separate bot metadata', async (t) => {
  const dir = await mkdtemp(join(process.cwd(), '.test-refs-scoped-'));
  t.after(() => rm(dir, { recursive: true, force: true }));
  const path = join(dir, 'refs.json');
  await writeFile(path, JSON.stringify({ legacy: ref('legacy') }));
  const store = new JsonConversationRefsStore(path);
  await store.load();
  for (const botAppId of ['bot-a', 'bot-b']) {
    await store.upsert(botAppId, 'shared', {
      ...ref('shared'),
      memberContext: { botAppId, conversationId: 'shared', tenantId: 'tenant', scope: 'team', teamId: `team-${botAppId}` },
    });
  }
  const loaded = (await new JsonConversationRefsStore(path).load()).refs;
  assert.deepEqual(loaded.get(refCacheKey(undefined, 'legacy')), ref('legacy'));
  assert.equal(loaded.get(refCacheKey('bot-a', 'shared')).memberContext.teamId, 'team-bot-a');
  assert.equal(loaded.get(refCacheKey('bot-b', 'shared')).memberContext.teamId, 'team-bot-b');
  assert.equal(loaded.has(refCacheKey(undefined, 'shared')), false);
});
