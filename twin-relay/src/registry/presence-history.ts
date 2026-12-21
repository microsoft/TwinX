// Copyright (c) Microsoft Corporation.
// Licensed under the MIT License.

import { DefaultAzureCredential } from '@azure/identity';
import { TableClient, TableServiceClient, odata, type TableEntity } from '@azure/data-tables';
import { createHmac, randomBytes, timingSafeEqual } from 'node:crypto';
import { mkdir, readFile, rename, writeFile } from 'node:fs/promises';
import { dirname, join } from 'node:path';
import { getInstanceId, instanceTableName } from '../shared/instance-config.js';

export interface PresenceEvent {
  id: string;
  botAppId: string;
  state: 'online' | 'offline';
  confirmedAt: number;
  previousState: 'online' | 'offline' | 'unknown';
  connectionId?: string;
  disconnectedAt?: number;
}

export interface PresenceRetention {
  retentionDays: number;
  maxRecordsPerBot: number;
}

export interface PresenceHistoryStore {
  append(event: PresenceEvent): Promise<void>;
  list(botAppId: string, options: { limit: number; cursor?: string }): Promise<{
    events: PresenceEvent[];
    cursor?: string;
  }>;
  prune(policy: PresenceRetention): Promise<{ deleted: number; hasMore: boolean }>;
}

export class PresenceHistoryCursorError extends Error {
  constructor() {
    super('Invalid or expired presence history cursor');
    this.name = 'PresenceHistoryCursorError';
  }
}

export const PRESENCE_EVENTS_TABLE_NAME = 'presenceevents';
const MAX_SCAN = 500;
const MAX_DELETE = 100;
const MAX_LOCAL_EVENTS = 50_000;
const DAY_MS = 86_400_000;
const MAX_TIME = Number.MAX_SAFE_INTEGER;
const KEY = /^[A-Za-z0-9_-]{1,128}$/;
const ROW_KEY = /^\d{16}_[A-Za-z0-9_-]{1,128}$/;

interface StoredEvent extends PresenceEvent {
  storedAt: number;
  etag?: string;
}
interface Position { botAppId: string; rowKey: string }
interface Sweep {
  policy: PresenceRetention;
  startedAt: number;
  after?: Position;
  botAppId?: string;
  kept: number;
}

function validateEvent(event: PresenceEvent): void {
  if (!event || typeof event.id !== 'string' || typeof event.botAppId !== 'string'
    || !KEY.test(event.id) || !KEY.test(event.botAppId)
    || !['online', 'offline'].includes(event.state)
    || !['online', 'offline', 'unknown'].includes(event.previousState)
    || !Number.isSafeInteger(event.confirmedAt) || event.confirmedAt < 0) {
    throw new Error('Invalid presence history event');
  }
}

function rowKey(event: PresenceEvent): string {
  return `${String(MAX_TIME - event.confirmedAt).padStart(16, '0')}_${event.id}`;
}

function publicEvent(row: PresenceEvent): PresenceEvent {
  return {
    id: row.id, botAppId: row.botAppId, state: row.state,
    confirmedAt: row.confirmedAt, previousState: row.previousState,
  };
}

function sameEvent(a: PresenceEvent, b: PresenceEvent): boolean {
  return JSON.stringify(publicEvent(a)) === JSON.stringify(publicEvent(b));
}

function compare(a: Position, b: Position): number {
  return a.botAppId < b.botAppId ? -1 : a.botAppId > b.botAppId ? 1
    : a.rowKey < b.rowKey ? -1 : a.rowKey > b.rowKey ? 1 : 0;
}

function position(row: PresenceEvent): Position {
  return { botAppId: row.botAppId, rowKey: rowKey(row) };
}

function status(error: unknown): number | undefined {
  return (error as { statusCode?: number })?.statusCode;
}

abstract class HistoryStore implements PresenceHistoryStore {
  private readonly cursorKey = randomBytes(32);
  private sweep?: Sweep;
  private pruneChain: Promise<unknown> = Promise.resolve();

  abstract append(event: PresenceEvent): Promise<void>;
  protected abstract rows(botAppId?: string, after?: Position, pageSize?: number): AsyncIterable<StoredEvent>;
  protected abstract remove(rows: StoredEvent[]): Promise<number>;

  async list(botAppId: string, options: { limit: number; cursor?: string }) {
    if (typeof botAppId !== 'string' || !KEY.test(botAppId)
      || !Number.isInteger(options.limit) || options.limit < 1 || options.limit > 100) {
      throw new Error('Presence history requires a valid bot ID and limit from 1 to 100');
    }
    let after: Position | undefined;
    if (options.cursor !== undefined) {
      try {
        if (options.cursor.length > 2048) throw new Error();
        const [body, signature, extra] = options.cursor.split('.');
        const expected = createHmac('sha256', this.cursorKey).update(body).digest();
        const actual = Buffer.from(signature, 'base64url');
        if (extra || actual.length !== expected.length || !timingSafeEqual(actual, expected)) throw new Error();
        const decoded = JSON.parse(Buffer.from(body, 'base64url').toString('utf8'));
        if (decoded.botAppId !== botAppId || decoded.limit !== options.limit || !ROW_KEY.test(decoded.rowKey)) throw new Error();
        after = { botAppId, rowKey: decoded.rowKey };
      } catch {
        throw new PresenceHistoryCursorError();
      }
    }
    const events: PresenceEvent[] = [];
    for await (const row of this.rows(botAppId, after, options.limit + 1)) {
      if (events.length === options.limit) {
        const body = Buffer.from(JSON.stringify({
          botAppId, limit: options.limit, rowKey: rowKey(events.at(-1)!),
        })).toString('base64url');
        const signature = createHmac('sha256', this.cursorKey).update(body).digest('base64url');
        return { events, cursor: `${body}.${signature}` };
      }
      events.push(publicEvent(row));
    }
    return { events };
  }

  prune(policy: PresenceRetention): Promise<{ deleted: number; hasMore: boolean }> {
    const fixed = { ...policy };
    const operation = this.pruneChain.catch(() => undefined).then(() => this.prunePass(fixed));
    this.pruneChain = operation;
    return operation;
  }

  private async prunePass(policy: PresenceRetention) {
    if (!Number.isSafeInteger(policy.retentionDays) || policy.retentionDays < 1 || policy.retentionDays > 365
      || !Number.isSafeInteger(policy.maxRecordsPerBot) || policy.maxRecordsPerBot < 1 || policy.maxRecordsPerBot > 10000) {
      throw new Error('Invalid presence retention: retentionDays must be 1-365 and maxRecordsPerBot 1-10000');
    }
    const prior = this.sweep;
    const sweep: Sweep = prior && JSON.stringify(prior.policy) === JSON.stringify(policy)
      ? { ...prior } : { policy, startedAt: Date.now(), kept: 0 };
    let scanned = 0;
    let hasMore = false;
    const candidates: StoredEvent[] = [];
    for await (const row of this.rows(undefined, sweep.after, 100)) {
      if (sweep.botAppId !== row.botAppId) {
        sweep.botAppId = row.botAppId;
        sweep.kept = 0;
      }
      // Ignore arrivals after this sweep began; count only its immutable older snapshot.
      if (row.storedAt < sweep.startedAt && row.confirmedAt <= sweep.startedAt) {
        if (row.confirmedAt < sweep.startedAt - policy.retentionDays * DAY_MS
          || sweep.kept >= policy.maxRecordsPerBot) {
          candidates.push(row);
        } else {
          sweep.kept++;
        }
      }
      sweep.after = position(row);
      scanned++;
      if (scanned === MAX_SCAN || candidates.length === MAX_DELETE) {
        hasMore = true;
        break;
      }
    }
    const deleted = await this.remove(candidates);
    this.sweep = hasMore ? sweep : undefined;
    return { deleted, hasMore };
  }
}

interface EventEntity extends TableEntity {
  id: string;
  state: PresenceEvent['state'];
  confirmedAt: number;
  previousState: PresenceEvent['previousState'];
}

export class TablePresenceHistoryStore extends HistoryStore {
  constructor(private readonly client: TableClient) { super(); }

  async append(event: PresenceEvent): Promise<void> {
    validateEvent(event);
    const fixed = publicEvent(event);
    const entity = { ...fixed, partitionKey: fixed.botAppId, rowKey: rowKey(fixed) };
    try {
      await this.client.createEntity(entity);
    } catch (error) {
      if (status(error) !== 409) throw error;
      const existing = await this.client.getEntity<EventEntity>(entity.partitionKey, entity.rowKey);
      if (!sameEvent({ ...existing, botAppId: entity.partitionKey }, fixed)) {
        throw new Error(`Presence history event ID conflict: ${fixed.id}`);
      }
    }
  }

  protected async *rows(botAppId?: string, after?: Position, pageSize = 100): AsyncIterable<StoredEvent> {
    const filter = botAppId
      ? (after ? odata`PartitionKey eq ${botAppId} and RowKey gt ${after.rowKey}` : odata`PartitionKey eq ${botAppId}`)
      : after
        ? odata`PartitionKey gt ${after.botAppId} or (PartitionKey eq ${after.botAppId} and RowKey gt ${after.rowKey})`
        : undefined;
    const pages = this.client.listEntities<EventEntity>({ queryOptions: { filter } }).byPage({ maxPageSize: pageSize });
    for await (const page of pages) {
      for (const entity of page) {
        const timestamp: unknown = entity.timestamp;
        const row: StoredEvent = {
          ...publicEvent({ ...entity, botAppId: entity.partitionKey! }),
          storedAt: timestamp instanceof Date ? timestamp.getTime()
            : typeof timestamp === 'string' ? Date.parse(timestamp) : NaN,
          etag: entity.etag,
        };
        validateEvent(row);
        if (!Number.isFinite(row.storedAt) || !row.etag || entity.rowKey !== rowKey(row)) {
          throw new Error(`Invalid presence history row: ${entity.partitionKey}/${entity.rowKey}`);
        }
        yield row;
      }
    }
  }

  protected async remove(rows: StoredEvent[]): Promise<number> {
    let deleted = 0;
    for (const row of rows) {
      try {
        await this.client.deleteEntity(row.botAppId, rowKey(row), { etag: row.etag });
        deleted++;
      } catch (error) {
        // A competing pruner deleted it, or a new append recreated it: never delete the replacement.
        if (status(error) !== 404 && status(error) !== 412) throw error;
      }
    }
    return deleted;
  }
}

export class JsonPresenceHistoryStore extends HistoryStore {
  private events: StoredEvent[] = [];
  private loaded?: Promise<void>;
  private writeChain: Promise<unknown> = Promise.resolve();

  constructor(private readonly path: string) { super(); }

  private load(): Promise<void> {
    return this.loaded ??= (async () => {
      let text: string;
      try { text = await readFile(this.path, 'utf8'); }
      catch (error) {
        if ((error as NodeJS.ErrnoException).code === 'ENOENT') return;
        throw error;
      }
      const parsed = JSON.parse(text);
      if (parsed.version !== 1 || !Array.isArray(parsed.events) || parsed.events.length > MAX_LOCAL_EVENTS) {
        throw new Error('Invalid presence history JSON file');
      }
      const ids = new Set<string>();
      for (const row of parsed.events) {
        validateEvent(row);
        const id = `${row.botAppId}:${row.id}`;
        if (!Number.isSafeInteger(row.storedAt) || row.storedAt < 0 || ids.has(id)) {
          throw new Error('Invalid presence history JSON row');
        }
        ids.add(id);
      }
      this.events = parsed.events.sort((a: StoredEvent, b: StoredEvent) => compare(position(a), position(b)));
    })();
  }

  private write(operation: () => Promise<void>): Promise<void> {
    const next = this.writeChain.catch(() => undefined).then(async () => { await this.load(); await operation(); });
    this.writeChain = next;
    return next;
  }

  private async persist(events: StoredEvent[]): Promise<void> {
    await mkdir(dirname(this.path), { recursive: true });
    const staging = `${this.path}.tmp`;
    await writeFile(staging, JSON.stringify({ version: 1, events }), 'utf8');
    await rename(staging, this.path);
    this.events = events;
  }

  async append(event: PresenceEvent): Promise<void> {
    validateEvent(event);
    const fixed = publicEvent(event);
    return this.write(async () => {
      const existing = this.events.find(row => row.botAppId === fixed.botAppId && row.id === fixed.id);
      if (existing) {
        if (!sameEvent(existing, fixed)) throw new Error(`Presence history event ID conflict: ${fixed.id}`);
        return;
      }
      if (this.events.length >= MAX_LOCAL_EVENTS) {
        throw new Error('Local presence history reached 50000 events; run retention cleanup before appending');
      }
      const events = [...this.events];
      const row = { ...fixed, storedAt: Date.now() };
      events.splice(this.lowerBound(position(row)), 0, row);
      await this.persist(events);
    });
  }

  private lowerBound(target: Position): number {
    let low = 0, high = this.events.length;
    while (low < high) {
      const mid = (low + high) >>> 1;
      if (compare(position(this.events[mid]), target) < 0) low = mid + 1;
      else high = mid;
    }
    return low;
  }

  protected async *rows(botAppId?: string, after?: Position): AsyncIterable<StoredEvent> {
    await this.writeChain.catch(() => undefined);
    await this.load();
    const snapshot = this.events;
    const start = after ?? (botAppId ? { botAppId, rowKey: '' } : undefined);
    for (let i = start ? this.lowerBound(start) : 0; i < snapshot.length; i++) {
      const row = snapshot[i];
      if (after && compare(position(row), after) <= 0) continue;
      if (botAppId && row.botAppId !== botAppId) break;
      yield row;
    }
  }

  protected async remove(rows: StoredEvent[]): Promise<number> {
    if (!rows.length) return 0;
    let deleted = 0;
    await this.write(async () => {
      const selected = new Set(rows);
      const events = this.events.filter(row => !selected.has(row));
      deleted = this.events.length - events.length;
      await this.persist(events);
    });
    return deleted;
  }
}

/**
 * Dedicated history only: no baseline/settings reads or migrations.
 * Cursors expire on store reopen. Prune resumes in memory across calls (restart
 * starts a fresh sweep); callers must yield/repeat while hasMore is true.
 * Each pass processes at most 500 rows, fetches at most 599 (Azure page tail),
 * and attempts at most 100 conditional deletes. Retention is eventually applied,
 * not an append-time cap; both limits apply (delete old OR excess), and policy/
 * cutoff stay fixed until the sweep ends or changes.
 * IDs identify immutable transitions: retry with the original timestamp/fields.
 * ponytail: JSON is a single-writer, 50000-event log with atomic whole-file writes;
 * use the Table backend for multi-worker deployments or larger histories.
 */
export async function openPresenceHistory(): Promise<PresenceHistoryStore> {
  const mode = (process.env.TWIN_REGISTRY_BACKEND ?? 'json').toLowerCase();
  const name = instanceTableName(PRESENCE_EVENTS_TABLE_NAME);
  if (getInstanceId() !== '0' && mode !== 'table') {
    throw new Error('Nonzero TWIN_INSTANCE_ID requires the Table backend and an independent empty data directory');
  }
  if (mode !== 'table') {
    const path = process.env.TWIN_RELAY_PRESENCE_HISTORY_PATH
      || (process.env.RUNNING_ON_AZURE === '1'
        ? '/home/data/twin-presence-history.json' : join(process.cwd(), '.twin-relay-presence-history.json'));
    return new JsonPresenceHistoryStore(path);
  }
  const endpoint = (process.env.TWIN_TABLE_ENDPOINT ?? '').replace(/\/$/, '');
  if (!endpoint) throw new Error('TWIN_REGISTRY_BACKEND=table but TWIN_TABLE_ENDPOINT is unset');
  const credential = new DefaultAzureCredential();
  try {
    await new TableServiceClient(endpoint, credential).createTable(name);
  } catch (error) {
    if ((error as { code?: string }).code !== 'TableAlreadyExists'
      && !/TableAlreadyExists|already exists/i.test((error as Error).message)) {
      throw new Error(`create ${name} table failed: ${(error as Error).message}`, { cause: error });
    }
  }
  return new TablePresenceHistoryStore(new TableClient(endpoint, name, credential));
}
