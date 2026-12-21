// Copyright (c) Microsoft Corporation.
// Licensed under the MIT License.

import { randomUUID } from 'node:crypto';
import type { TableClient } from '@azure/data-tables';
import { mkdir, readFile, readdir, writeFile } from 'node:fs/promises';
import { join, resolve, sep } from 'node:path';
import { normalizeTeamsManifestTemplate } from './teams-manifest-template.js';

const PARTITION = 'manifestTemplates';
export interface ManifestVersion {
  id: string;
  label: string;
  template: string;
  appVersion: string;
  createdAt: number;
  createdBy: string;
}
export interface ManifestHead { activeVersionId: string; revision: string }
export class ManifestVersionError extends Error {
  constructor(public readonly status: number, message: string) { super(message); }
}
function status(err: unknown): number | undefined {
  return err !== null && typeof err === 'object' && 'statusCode' in err ? Number(err.statusCode) : undefined;
}
function validId(id: string): void {
  if (!/^v-\d+\.\d+\.\d+$/.test(id)) throw new ManifestVersionError(400, 'Invalid template version; use the Teams app version.');
}

/** Immutable revisions and one separately guarded active pointer, not general admin settings. */
export class ManifestVersions {
  constructor(private readonly storage: {
    table: TableClient | null;
    localDir: string;
    replaceLocalHead: (path: string, head: ManifestHead, expectedRevision: string) => void;
  }) {}

  private async headOrNull(): Promise<ManifestHead | null> {
    if (this.storage.table) {
      try {
        const e = await this.storage.table.getEntity<{ activeVersionId: string }>(PARTITION, 'active');
        validId(e.activeVersionId);
        return { activeVersionId: e.activeVersionId, revision: e.etag };
      } catch (err) { if (status(err) === 404) return null; throw err; }
    }
    try {
      const head = JSON.parse(await readFile(join(this.storage.localDir, 'active.json'), 'utf8')) as ManifestHead;
      validId(head.activeVersionId);
      if (typeof head.revision !== 'string' || !head.revision) throw new Error('Invalid template head revision');
      return head;
    } catch (err) { if ((err as NodeJS.ErrnoException).code === 'ENOENT') return null; throw err; }
  }

  async head(): Promise<ManifestHead> {
    const head = await this.headOrNull();
    if (!head) throw new Error('Manifest version store is not initialized');
    return head;
  }

  async init(template: string): Promise<void> {
    if (await this.headOrNull()) return;
    const normalized = normalizeTeamsManifestTemplate(template);
    const seed: ManifestVersion = {
      id: `v-${JSON.parse(normalized).version}`,
      label: 'Imported active template', template: normalized,
      appVersion: JSON.parse(normalized).version, createdAt: 0, createdBy: 'migration',
    };
    if (!this.storage.table) await mkdir(this.storage.localDir, { recursive: true });
    try { await this.create(seed); } catch (err) {
      if (status(err) !== 409 && (err as NodeJS.ErrnoException).code !== 'EEXIST') throw err;
      if ((await this.get(seed.id)).template !== normalized) throw new Error('Conflicting imported manifest revision');
    }
    try {
      if (this.storage.table) {
        await this.storage.table.createEntity({ partitionKey: PARTITION, rowKey: 'active', activeVersionId: seed.id });
      } else {
        await writeFile(join(this.storage.localDir, 'active.json'), JSON.stringify({
          activeVersionId: seed.id, revision: randomUUID(),
        }), { flag: 'wx' });
      }
    } catch (err) {
      if (status(err) !== 409 && (err as NodeJS.ErrnoException).code !== 'EEXIST') throw err;
    }
    await this.head();
  }

  private localVersionPath(id: string): string {
    const m = /^v-(\d+\.\d+\.\d+)$/.exec(id);
    if (!m) throw new ManifestVersionError(400, 'Invalid template version; use the Teams app version.');
    const base = resolve(this.storage.localDir);
    const target = resolve(base, `v-${m[1]}.json`);
    if (!target.startsWith(base + sep)) {
      throw new ManifestVersionError(400, 'Invalid template version; use the Teams app version.');
    }
    return target;
  }

  private async create(version: ManifestVersion): Promise<void> {
    if (this.storage.table) {
      await this.storage.table.createEntity({ partitionKey: PARTITION, rowKey: version.id, ...version });
    } else {
      await writeFile(this.localVersionPath(version.id), JSON.stringify(version), { flag: 'wx' });
    }
  }

  async save(input: { template: unknown; label: unknown }, actor: string): Promise<ManifestVersion> {
    if (typeof input.label !== 'string' || !input.label.trim() || input.label.trim().length > 100) {
      throw new ManifestVersionError(400, 'Provide a change note of 1-100 characters.');
    }
    const template = normalizeTeamsManifestTemplate(input.template);
    const version: ManifestVersion = {
      id: `v-${JSON.parse(template).version}`, label: input.label.trim(), template,
      appVersion: JSON.parse(template).version, createdAt: Date.now(), createdBy: actor,
    };
    try { await this.create(version); } catch (err) {
      if (status(err) === 409 || (err as NodeJS.ErrnoException).code === 'EEXIST') {
        throw new ManifestVersionError(409, `Version ${version.appVersion} already exists. Increase the Teams app version in the JSON; saved versions cannot be overwritten.`);
      }
      throw err;
    }
    return version;
  }

  async get(id: string): Promise<ManifestVersion> {
    validId(id);
    let value: ManifestVersion;
    try {
      value = this.storage.table
        ? await this.storage.table.getEntity<ManifestVersion>(PARTITION, id)
        : JSON.parse(await readFile(this.localVersionPath(id), 'utf8'));
    } catch (err) {
      if (status(err) === 404 || (err as NodeJS.ErrnoException).code === 'ENOENT') throw new ManifestVersionError(404, 'Template revision not found.');
      throw err;
    }
    if (value.id !== id || typeof value.label !== 'string' || typeof value.createdAt !== 'number'
      || typeof value.createdBy !== 'string') throw new Error('Invalid stored manifest revision');
    const template = normalizeTeamsManifestTemplate(value.template);
    return { id, label: value.label, template, appVersion: JSON.parse(template).version,
      createdAt: value.createdAt, createdBy: value.createdBy };
  }

  async list(): Promise<Omit<ManifestVersion, 'template'>[]> {
    const rows: Omit<ManifestVersion, 'template'>[] = [];
    if (this.storage.table) {
      for await (const e of this.storage.table.listEntities<ManifestVersion>({
        queryOptions: { filter: `PartitionKey eq '${PARTITION}' and RowKey ne 'active'`,
          select: ['id', 'label', 'appVersion', 'createdAt', 'createdBy'] },
      })) {
        rows.push({ id: e.id, label: e.label, appVersion: e.appVersion, createdAt: e.createdAt, createdBy: e.createdBy });
      }
    } else {
      for (const file of await readdir(this.storage.localDir)) {
        if (!file.startsWith('v-') || !file.endsWith('.json')) continue;
        const { template: _template, ...version } = await this.get(file.slice(0, -5));
        rows.push(version);
      }
    }
    return rows.sort((a, b) => b.createdAt - a.createdAt || a.id.localeCompare(b.id));
  }

  async activate(id: string, expectedRevision: string): Promise<ManifestHead> {
    if (!expectedRevision || expectedRevision === '*') throw new ManifestVersionError(400, 'An exact active revision is required.');
    await this.get(id);
    if (this.storage.table) {
      try {
        const result = await this.storage.table.updateEntity(
          { partitionKey: PARTITION, rowKey: 'active', activeVersionId: id }, 'Replace', { etag: expectedRevision });
        return { activeVersionId: id, revision: result.etag ?? (await this.head()).revision };
      } catch (err) {
        if (status(err) === 412) throw new ManifestVersionError(412, 'Active template changed elsewhere. Refresh and compare before enabling.');
        throw err;
      }
    }
    const head = { activeVersionId: id, revision: randomUUID() };
    this.storage.replaceLocalHead(join(this.storage.localDir, 'active.json'), head, expectedRevision);
    return head;
  }

  async activeTemplate(): Promise<string> {
    return (await this.get((await this.head()).activeVersionId)).template;
  }
}
