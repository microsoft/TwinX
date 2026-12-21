// Copyright (c) Microsoft Corporation.
// Licensed under the MIT License.

import { mkdirSync } from 'node:fs';
import { dirname } from 'node:path';
import { DatabaseSync } from 'node:sqlite';
import { serialize, deserialize } from 'node:v8';
import { InMemoryPeerStore, type PeerStoreState } from './memory-store.js';
import type { BotRecord, ParticipationRecord, ScopeMetadata, DurableMessage, DeliveryAttempt, DurableTask } from './types.js';
import { taskMetadataJson } from './content.js';

const object = (value: unknown): value is Record<string, unknown> =>
  !!value && typeof value === 'object' && !Array.isArray(value);
const fields = (value: unknown, strings: string[], numbers: string[] = []): value is Record<string, unknown> =>
  object(value) && strings.every(key => typeof value[key] === 'string')
  && numbers.every(key => typeof value[key] === 'number' && Number.isFinite(value[key]));

function map<T>(value: unknown, valid: (row: unknown) => row is T): Map<string, T> {
  if (!(value instanceof Map)) throw new Error('Invalid local Peer snapshot map.');
  const result = new Map<string, T>();
  for (const [key, row] of value) {
    if (typeof key !== 'string' || !valid(row)) throw new Error('Invalid local Peer snapshot row.');
    result.set(key, row);
  }
  return result;
}

function decode(data: Uint8Array): PeerStoreState {
  const value: unknown = deserialize(data);
  if (!object(value) || value.version !== 1 || !object(value.state)) throw new Error('Unsupported local Peer snapshot.');
  const state = value.state;
  return {
    bots: map(state.bots, (row): row is BotRecord => fields(row,
      ['botId', 'relayOid', 'homeRelayUrl', 'displayName', 'createdAt', 'updatedAt'])),
    participations: map(state.participations, (row): row is ParticipationRecord => fields(row, ['botId', 'scopeId', 'reportedAt'])),
    scopes: map(state.scopes, (row): row is ScopeMetadata => fields(row, ['scopeId', 'updatedAt', 'updatedByBotId'])),
    messages: map(state.messages, (row): row is DurableMessage => fields(row,
      ['key', 'messageId', 'senderBotId', 'targetBotId', 'scopeId', 'contextId', 'acknowledgementId', 'payloadJson', 'payloadHash', 'status'],
      ['attemptCount', 'acceptedAtMs', 'expiresAtMs', 'nextAttemptAtMs', 'leaseUntilMs'])
      && ['pending', 'delivering', 'delivered', 'expired', 'failed'].includes(String(row.status))),
    attempts: map(state.attempts, (rows): rows is DeliveryAttempt[] => Array.isArray(rows)
      && rows.every(row => fields(row, ['messageKey', 'outcome'], ['attemptNumber', 'startedAtMs'])
        && ['started', 'delivered', 'retry', 'failed', 'expired'].includes(String(row.outcome)))),
    tasks: map(state.tasks, (row): row is DurableTask => fields(row,
      ['key', 'taskId', 'contextId', 'submissionMessageId', 'requestId', 'senderBotId', 'targetBotId', 'scopeId',
        'sourceRelayOid', 'payloadJson', 'payloadHash', 'taskJson', 'deliveryStatus'],
      ['attemptCount', 'revision', 'createdAtMs', 'updatedAtMs', 'expiresAtMs', 'nextActionAtMs', 'leaseUntilMs'])
      && ['pending', 'delivering', 'tracking', 'terminal', 'failed'].includes(String(row.deliveryStatus))),
  };
}

/** Run-local persistence, not an Azure Table emulator or a production storage option. */
export class SqlitePeerStore extends InMemoryPeerStore {
  private readonly db: DatabaseSync;
  private revision = 0;
  private committed: PeerStoreState = this.snapshot();
  private initialized = false;

  constructor(file: string) {
    super();
    mkdirSync(dirname(file), { recursive: true });
    this.db = new DatabaseSync(file);
    this.db.exec('CREATE TABLE IF NOT EXISTS peer_snapshot (id INTEGER PRIMARY KEY CHECK(id=1), revision INTEGER NOT NULL, data BLOB NOT NULL)');
  }

  override async initialize(): Promise<void> {
    const row = this.db.prepare('SELECT revision, data FROM peer_snapshot WHERE id=1').get();
    if (row) {
      if (typeof row.revision !== 'number' || !(row.data instanceof Uint8Array)) throw new Error('Invalid local Peer snapshot.');
      this.restore(decode(row.data));
      this.revision = row.revision;
    }
    this.committed = this.snapshot();
    this.initialized = true;
  }

  protected override checkpoint(): void {
    try {
      if (!this.initialized) throw new Error('Initialize the local Peer store before use.');
      const state = this.snapshot();
      const stored = this.snapshot();
      for (const row of stored.messages.values()) {
        row.payloadJson = '';
        if (row.lastError) row.lastError = row.lastError === 'CONTENT_UNAVAILABLE' ? row.lastError : 'DELIVERY_FAILED';
      }
      for (const row of stored.tasks.values()) {
        row.payloadJson = '';
        row.taskJson = taskMetadataJson(row.taskJson);
        if (row.lastError) row.lastError = row.lastError === 'CONTENT_UNAVAILABLE' ? row.lastError : 'DELIVERY_FAILED';
      }
      for (const attempts of stored.attempts.values()) {
        for (const row of attempts) if (row.error) row.error = 'DELIVERY_FAILED';
      }
      // ponytail: O(state) snapshots suit isolated test runs; use row-level storage before large workloads.
      const row = this.db.prepare(`INSERT INTO peer_snapshot(id, revision, data) VALUES(1, 1, ?)
        ON CONFLICT(id) DO UPDATE SET revision=revision+1, data=excluded.data WHERE revision=?
        RETURNING revision`).get(serialize({ version: 1, state: stored }), this.revision);
      if (!row || typeof row.revision !== 'number') throw new Error('Local Peer store changed in another process; reopen before writing.');
      this.revision = row.revision;
      this.committed = state;
    } catch (error) {
      this.restore(this.committed);
      throw error;
    }
  }

  close(): void { this.db.close(); }
}
