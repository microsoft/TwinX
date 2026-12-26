// Copyright (c) Microsoft Corporation.
// Licensed under the MIT License.

import test from 'node:test';
import assert from 'node:assert/strict';
import { randomUUID } from 'node:crypto';
import { readFileSync, writeFileSync, unlinkSync, mkdtempSync, rmSync } from 'node:fs';
import { tmpdir } from 'node:os';
import { join } from 'node:path';
import { createRequire } from 'node:module';
import { spawnSync } from 'node:child_process';
import Database from 'better-sqlite3';
import { migrate, openDb, SCHEMA_VERSION } from '../dist/db.js';
import { readLocalOverrides, resolveConfigPaths } from '../dist/config.js';
import { ConversationsRepo } from '../dist/repo/conversations.js';
const { migrationHashes } = createRequire(import.meta.url)('../scripts/migration-hashes.cjs');

function database(t, version) {
  const db = new Database(':memory:');
  t.after(() => db.close());
  migrate(db, version);
  return db;
}

async function variant(t, change, hashes) {
  const path = new URL(`../dist/db-ledger-test-${randomUUID()}.js`, import.meta.url);
  const source = readFileSync(new URL('../dist/db.js', import.meta.url), 'utf8');
  let changed = change(source);
  assert.notEqual(changed, source);
  if (hashes) {
    const manifest = new URL(path.href.replace(/\.js$/, '.json'));
    writeFileSync(manifest, JSON.stringify(hashes));
    t.after(() => unlinkSync(manifest));
    changed = changed.replace("'db-migration-hashes.json'", `'${manifest.pathname.split('/').at(-1)}'`);
  }
  writeFileSync(path, changed);
  t.after(() => unlinkSync(path));
  return import(path.href);
}

test('fresh migration records each real transaction and reopening is a no-op', t => {
  const dir = mkdtempSync(join(tmpdir(), 'twin-ledger-'));
  t.after(() => rmSync(dir, { recursive: true, force: true }));
  const path = join(dir, 'test.db');
  let db = openDb(path);
  try {
    const result = migrate(db);
    const rows = db.prepare('SELECT * FROM schema_migrations ORDER BY version').all();
    assert.deepEqual(rows.map(row => row.version), result.applied);
    assert.ok(rows.every(row => row.backfilled === 0 && row.applied_at > 0 && /^[a-f0-9]{64}$/.test(row.hash)));
    assert.equal(db.pragma('user_version', { simple: true }), SCHEMA_VERSION);
    db.close();
    db = openDb(path);
    const before = db.serialize();
    assert.deepEqual(migrate(db).applied, []);
    assert.deepEqual(db.serialize(), before);
  } finally {
    db.close();
  }
});

for (const version of [1, 65, 97, 104]) {
  test(`legacy v${version} backfills only known historical versions and preserves data`, t => {
    const db = database(t, version);
    const expected = db.prepare('SELECT version FROM schema_migrations ORDER BY version').all();
    db.exec(`DROP TABLE schema_migrations;
      INSERT INTO conversations(id,kind,service_url,first_seen_at) VALUES ('kept','personal','https://example.test',1)`);
    const result = migrate(db);
    assert.deepEqual(db.prepare('SELECT version FROM schema_migrations WHERE backfilled=1 ORDER BY version').all(), expected);
    assert.deepEqual(db.prepare('SELECT version FROM schema_migrations WHERE backfilled=0 ORDER BY version').all(),
      result.applied.map(version => ({ version })));
    assert.equal(db.prepare("SELECT first_seen_at FROM conversations WHERE id='kept'").get().first_seen_at, 1);
    const before = db.serialize();
    assert.deepEqual(migrate(db).applied, []);
    assert.deepEqual(db.serialize(), before);
  });
}

for (const legacy of [false, true]) {
  for (const field of ['description', 'hash']) {
    test(`${legacy ? 'backfilled' : 'applied'} ${field} collision fails before pending DDL`, t => {
      const db = database(t, 103);
      if (legacy) {
        db.exec('DROP TABLE schema_migrations');
        migrate(db, 103);
      }
      db.prepare(`UPDATE schema_migrations SET ${field}=? WHERE version=103`).run('other branch');
      const before = db.serialize();
      assert.throws(() => migrate(db), error =>
        /Migration collision at v103/.test(error.message)
        && error.message.includes('other branch')
        && error.message.includes('persist active native diagnostic tasks')
        && /renumber/i.test(error.message));
      assert.deepEqual(db.serialize(), before);
    });
  }
}

test('a different migration body at the same version is rejected, not silently skipped', async t => {
  const db = database(t, 104);
  const change = source =>
    source.replace("ALTER TABLE schedules ADD COLUMN coalesce_latest INTEGER NOT NULL DEFAULT 0",
      "ALTER TABLE schedules ADD COLUMN coalesce_latest INTEGER NOT NULL DEFAULT 1");
  const hashes = migrationHashes(change(readFileSync(new URL('../src/db.ts', import.meta.url), 'utf8')));
  const changed = await variant(t, change, hashes);
  const before = db.serialize();
  assert.throws(() => changed.migrate(db), /Migration collision at v104.*renumber/);
  assert.deepEqual(db.serialize(), before);
});

test('duplicate versions fail at module load with both descriptions', async t => {
  await assert.rejects(variant(t, source =>
    source.replace('const migrationIdentities =', `MIGRATIONS.push({ version: 104, description: 'colliding branch', up: () => {} });
const migrationIdentities =`)), /Duplicate migration v104.*coalescing.*colliding branch.*Renumber/);
});

test('line endings do not change executable migration identity', async t => {
  const db = database(t);
  const crlf = await variant(t, source => source.replace(/\r?\n/g, '\r\n'));
  const before = db.serialize();
  assert.deepEqual(crlf.migrate(db).applied, []);
  assert.deepEqual(db.serialize(), before);
  const source = readFileSync(new URL('../src/db.ts', import.meta.url), 'utf8');
  assert.deepEqual(migrationHashes(source.replace(/\r?\n/g, '\r\n')), migrationHashes(source.replace(/\r\n/g, '\n')));
});

test('source-mode development and compiled builds share migration identities', () => {
  const result = spawnSync(process.execPath, ['--import', 'tsx', '--input-type=module', '-e', `
    import assert from 'node:assert/strict';
    import Database from 'better-sqlite3';
    import { migrate } from './dist/db.js';
    import { migrate as sourceMigrate } from './src/db.ts';
    for (const [first, second] of [[migrate, sourceMigrate], [sourceMigrate, migrate]]) {
      const db = new Database(':memory:');
      try {
        first(db);
        const before = db.serialize();
        assert.deepEqual(second(db).applied, []);
        assert.deepEqual(db.serialize(), before);
      } finally { db.close(); }
    }
  `], { cwd: new URL('../', import.meta.url), encoding: 'utf8' });
  assert.equal(result.status, 0, result.stderr);
});

test('a ledger insert failure rolls back DDL and user_version, then retry succeeds', t => {
  const db = database(t, 103);
  db.exec(`CREATE TRIGGER reject_ledger BEFORE INSERT ON schema_migrations
    WHEN NEW.version=104 BEGIN SELECT RAISE(ABORT, 'ledger write failed'); END`);
  const before = db.serialize();
  assert.throws(() => migrate(db), /ledger write failed/);
  assert.deepEqual(db.serialize(), before);
  assert.equal(db.pragma('user_version', { simple: true }), 103);
  assert.equal(db.prepare("SELECT 1 FROM pragma_table_info('schedules') WHERE name='coalesce_latest'").get(), undefined);
  db.exec('DROP TRIGGER reject_ledger');
  assert.deepEqual(migrate(db).applied, [104, 105, 106, 107, 108, 109, 110, 111, 112, 113, 114, 115, 116, 117, 118, 119, 120]);
  assert.equal(db.prepare('SELECT backfilled FROM schema_migrations WHERE version=104').get().backfilled, 0);
});

test('missing history in an existing ledger is not silently synthesized', t => {
  const db = database(t, 104);
  db.exec('DELETE FROM schema_migrations WHERE version=103');
  const before = db.serialize();
  assert.throws(() => migrate(db), /Missing migration ledger entry at v103.*renumber/);
  assert.deepEqual(db.serialize(), before);
});

test('legacy autoGuildWebhook override and populated guild_webhook_token DB rows load cleanly', async t => {
  const dir = mkdtempSync(join(tmpdir(), 'twin-legacy-guild-'));
  t.after(() => rmSync(dir, { recursive: true, force: true }));

  const paths = resolveConfigPaths(dir);
  writeFileSync(paths.overridesPath, JSON.stringify({
    autoGuildWebhook: true,
    model: 'gpt-5.6-luna',
  }));
  const loaded = await readLocalOverrides(paths, true);
  assert.deepEqual(loaded, { model: 'gpt-5.6-luna' });
  assert.equal('autoGuildWebhook' in loaded, false);

  const db = openDb(join(dir, 'twin.db'));
  try {
    migrate(db);
    const convs = new ConversationsRepo(db);
    const channelId = '19:legacy-guild@thread.tacv2';
    const threadId = `${channelId};messageid=1001`;
    convs.upsertOnActivity({ id: channelId, kind: 'channel', serviceUrl: 'https://smba.example/' });
    convs.upsertOnActivity({ id: threadId, kind: 'channel', serviceUrl: 'https://smba.example/' });
    db.prepare('UPDATE conversations SET guild_webhook_token = ? WHERE id = ?').run('legacy-token-hex', channelId);

    const rehydrated = new ConversationsRepo(db);
    const rootRow = rehydrated.get(channelId);
    const threadRow = rehydrated.getEffective(threadId);
    assert.equal(rootRow?.id, channelId);
    assert.equal(threadRow?.id, threadId);
    assert.equal('guildWebhookToken' in rootRow, false);
    assert.equal('guildWebhookToken' in threadRow, false);
  } finally {
    db.close();
  }
});
