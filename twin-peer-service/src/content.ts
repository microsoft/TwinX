// Copyright (c) Microsoft Corporation.
// Licensed under the MIT License.

import { Task as TaskCodec } from '@a2a-js/sdk';
import { HttpError } from './errors.js';

export const TASK_CONTENT_TTL_MS = 24 * 60 * 60_000;
export const RESULT_CONTENT_TTL_MS = 15 * 60_000;

/** Process-local bodies; reservations include concurrent writes and the old value. */
export class TransientContent<T extends object> {
  private readonly rows = new Map<string, { value: T; bytes: number; revision: number; expiresAt: number; timer: NodeJS.Timeout }>();
  private bytes = 0;
  private reservedBytes = 0;
  private reservations = 0;
  private readonly publishing = new Map<string, {
    count: number; revision: number; done: Promise<void>; release: () => void;
  }>();

  constructor(private readonly maxBytes = 16 * 1024 * 1024, private readonly maxEntries = 1_000) {}

  get(key: string): T | undefined {
    const row = this.rows.get(key);
    if (row && row.expiresAt <= Date.now()) this.delete(key);
    return this.rows.get(key)?.value;
  }

  async read(key: string): Promise<T | undefined> {
    // A committed row may be visible before its write response publishes the body.
    for (let pending = this.publishing.get(key); pending; pending = this.publishing.get(key)) await pending.done;
    return this.get(key);
  }

  delete(key: string): void {
    const row = this.rows.get(key);
    if (!row) return;
    clearTimeout(row.timer);
    this.bytes -= row.bytes;
    this.rows.delete(key);
  }

  async write<R>(key: string, value: T, ttlMs: number, persist: () => Promise<R>, revision = 0): Promise<R> {
    const expiresAt = Date.now() + Math.min(ttlMs, 2_147_483_647);
    const bytes = JSON.stringify(value).length * 2;
    if (this.bytes + this.reservedBytes + bytes > this.maxBytes
      || this.rows.size + this.reservations + (this.rows.has(key) ? 0 : 1) > this.maxEntries) {
      throw new HttpError(503, 'PEER_CONTENT_CAPACITY: transient content storage is full');
    }
    this.reservedBytes += bytes;
    this.reservations++;
    let pending = this.publishing.get(key);
    if (!pending) {
      let release!: () => void;
      const done = new Promise<void>(resolve => { release = resolve; });
      pending = { count: 0, revision: -1, done, release };
      this.publishing.set(key, pending);
    }
    pending.count++;
    try {
      const result = await persist();
      if (Math.max(this.rows.get(key)?.revision ?? -1, pending.revision) > revision) return result;
      pending.revision = revision;
      this.delete(key);
      if (expiresAt > Date.now()) {
        const timer = setTimeout(() => this.delete(key), expiresAt - Date.now());
        timer.unref();
        this.rows.set(key, { value, bytes, revision, expiresAt, timer });
        this.bytes += bytes;
      }
      return result;
    } finally {
      this.reservedBytes -= bytes;
      this.reservations--;
      if (--pending.count === 0) {
        this.publishing.delete(key);
        pending.release();
      }
    }
  }
}

export function taskMetadataJson(json: string): string {
  const task = TaskCodec.fromJSON(JSON.parse(json));
  task.history = [];
  task.artifacts = [];
  if (task.status) task.status.message = undefined;
  return JSON.stringify(TaskCodec.toJSON(task));
}

export function restoreTaskContent(json: string, content?: string): string {
  if (!content) return json;
  const task = TaskCodec.fromJSON(JSON.parse(json));
  const body = TaskCodec.fromJSON(JSON.parse(content));
  task.history = body.history;
  if (task.status?.state === body.status?.state) {
    task.artifacts = body.artifacts;
    if (task.status) task.status.message = body.status?.message;
  }
  return JSON.stringify(TaskCodec.toJSON(task));
}
