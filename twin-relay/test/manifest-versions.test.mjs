// Copyright (c) Microsoft Corporation.
// Licensed under the MIT License.

import assert from 'node:assert/strict';
import test from 'node:test';
import { mkdtemp, rm, writeFile, readFile } from 'node:fs/promises';
import { tmpdir } from 'node:os';
import { join } from 'node:path';
import { AdminSettingsStore } from '../dist/portal/admin-settings.js';
import { DEFAULT_TEAMS_MANIFEST_TEMPLATE } from '../dist/portal/teams-manifest-template.js';
import { renderManifestEditor } from '../dist/portal/manifest-editor.js';
import { runInNewContext } from 'node:vm';

class Table {
  rows = new Map();
  failWrites = false;
  key(p, r) { return p + ':' + r; }
  async getEntity(p, r) {
    const value = this.rows.get(this.key(p, r));
    if (!value) throw Object.assign(Error('missing'), { statusCode: 404 });
    return structuredClone(value);
  }
  async createEntity(value) {
    if (this.failWrites) throw Error('unavailable');
    const key = this.key(value.partitionKey, value.rowKey);
    if (this.rows.has(key)) throw Object.assign(Error('exists'), { statusCode: 409 });
    this.rows.set(key, { ...value, etag: '1' });
    return { etag: '1' };
  }
  async updateEntity(value, mode, { etag }) {
    if (this.failWrites) throw Error('unavailable');
    const current = await this.getEntity(value.partitionKey, value.rowKey);
    assert.equal(mode, 'Replace');
    if (etag !== current.etag) throw Object.assign(Error('conflict'), { statusCode: 412 });
    const next = String(Number(etag) + 1);
    this.rows.set(this.key(value.partitionKey, value.rowKey), { ...value, etag: next });
    return { etag: next };
  }
  async *listEntities({ queryOptions }) {
    assert.match(queryOptions.filter, /manifestTemplates/);
    for (const row of this.rows.values()) {
      if (row.partitionKey === 'manifestTemplates' && row.rowKey !== 'active') yield structuredClone(row);
    }
  }
}

for (const backend of ['local', 'table']) {
  test(`${backend}: import custom active content, immutable unified versions, separate activation and concurrent safety`, async t => {
    const dir = await mkdtemp(join(tmpdir(), 'manifest-version-'));
    t.after(() => rm(dir, { recursive: true, force: true }));
    const template = JSON.parse(DEFAULT_TEAMS_MANIFEST_TEMPLATE);
    template.version = '1.5.0'; template.description.full = 'Existing administrator customization';
    template.$schema = 'https://developer.microsoft.com/json-schemas/teams/vDevPreview/MicrosoftTeams.schema.json';
    template.manifestVersion = 'devPreview';
    template.packageName = 'com.example.{{ownerUpnLocal}}';
    template.bots[0].supportsSessions = true;
    const legacy = { botOfflineAutoReply: 'Keep', teamsManifestTemplate: JSON.stringify(template) };
    const table = new Table();
    let open;
    if (backend === 'local') {
      await writeFile(join(dir, 'admin-settings.json'), JSON.stringify({ version: 1, revision: 1, ...legacy }));
      open = () => AdminSettingsStore.local(join(dir, 'settings.json'));
    } else {
      await table.createEntity({ partitionKey: 'portal', rowKey: 'settings', ...legacy });
      open = () => new AdminSettingsStore({ table });
    }
    const store = open();
    await store.init(async () => false);
    const versions = store.manifestVersions;
    const initial = await versions.head();
    assert.equal(initial.activeVersionId, 'v-1.5.0');
    assert.deepEqual(JSON.parse(await store.readTeamsManifestTemplate()), template, 'new defaults do not rewrite saved preview templates');
    const settings = store.getCached();
    template.version = '1.5.1';
    const input = { template: JSON.stringify(template), label: 'New release' };
    const saves = await Promise.allSettled([versions.save(input, 'admin-a'), versions.save(input, 'admin-b')]);
    assert.equal(saves.filter(r => r.status === 'fulfilled').length, 1);
    assert.equal(saves.filter(r => r.status === 'rejected')[0].reason.status, 409);
    assert.equal((await versions.head()).activeVersionId, initial.activeVersionId);
    assert.equal((await versions.get('v-1.5.1')).appVersion, '1.5.1');
    assert.equal((await versions.list()).length, 2);
    assert.ok((await versions.list()).every(v => !('template' in v)));
    const sibling = open();
    await sibling.init(async () => false);
    const active = await sibling.manifestVersions.activate('v-1.5.1', initial.revision);
    assert.equal(JSON.parse(await store.readTeamsManifestTemplate()).version, '1.5.1');
    assert.deepEqual(store.getCached(), settings);
    await assert.rejects(versions.activate(initial.activeVersionId, initial.revision), err => err.status === 412);
    await assert.rejects(versions.activate('../active', active.revision), err => err.status === 400);
    await assert.rejects(versions.activate('v-99.0.0', active.revision), err => err.status === 404);
    await assert.rejects(versions.activate('v-1.5.1', '*'), err => err.status === 400);
    await versions.activate('v-1.5.0', active.revision);
    assert.equal(JSON.parse(await sibling.readTeamsManifestTemplate()).version, '1.5.0');
    await store.update({ agentAuthMode: 'legacy', botOfflineAutoReply: 'New unrelated reply' }, settings.revision);
    assert.equal((await versions.head()).activeVersionId, initial.activeVersionId);
    await open().init(async () => false);
    assert.equal((await versions.list()).length, 2, 'startup does not add a duplicate version');
    if (backend === 'table') {
      table.failWrites = true;
      await assert.rejects(versions.activate('v-1.5.1', (await versions.head()).revision), /unavailable/);
      assert.equal((await versions.head()).activeVersionId, initial.activeVersionId);
    }
  });
}

test('editor exposes independent save/enable, native Monaco diff, local assets and unified automatic versions', async () => {
  const page = renderManifestEditor({ oid: 'admin', upn: 'admin@example.com', name: 'Admin', exp: 0 });
  assert.match(page, /Save new version/);
  assert.match(page, /Enable selected version/);
  assert.match(page, /Template version = Teams app/);
  assert.doesNotMatch(page, /sidebar-note|studio-tag|Compare, save, then enable/);
  assert.doesNotMatch(page, /action="\/portal\/admin\/settings"/);
  const script = await readFile(new URL('../public/manifest-editor/editor.js', import.meta.url), 'utf8');
  assert.match(script, /createDiffEditor/);
  assert.match(script, /theme: editorTheme\(\)/);
  assert.match(script, /monaco\.editor\.setTheme\(editorTheme\(\)\)/);
  assert.doesNotMatch(script, /defineTheme|Template \/ Teams app version/);
  assert.match(script, /Saved\. Not enabled\./);
  assert.match(script, /enableSchemaRequest: false/);
  assert.match(script, /beforeunload/);
  assert.match(script, /textContent = `v\$\{v.appVersion\}/);
  assert.doesNotMatch(script, /https:\/\/.*monaco|innerHTML/);
  const autoVersion = script.match(/function nextVersion\(\) \{[\s\S]*?\n  \}/)?.[0];
  assert.ok(autoVersion);
  assert.equal(runInNewContext(`${autoVersion}; nextVersion()`, { data: {
    versions: [{ appVersion: '1.9.9' }, { appVersion: '1.10.2' }, { appVersion: '1.2.1' }],
    defaultTemplate: '{"version":"1.2.1"}',
  } }), '1.10.3');
  assert.equal(runInNewContext(`${autoVersion}; nextVersion()`, { data: {
    versions: [{ appVersion: '2.0.0' }], defaultTemplate: '{"version":"1.2.1"}',
  } }), '2.0.1');
  assert.match(script, /template\.version = nextVersion\(\)/);
  assert.doesNotMatch(page, /new-default|New from code default/);
});
