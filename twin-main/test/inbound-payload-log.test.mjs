// Copyright (c) Microsoft Corporation.
// Licensed under the MIT License.

import assert from 'node:assert/strict';
import { execFileSync } from 'node:child_process';
import {
  existsSync, linkSync, mkdirSync, mkdtempSync, readdirSync, readFileSync, rmSync, symlinkSync, writeFileSync,
} from 'node:fs';
import { tmpdir } from 'node:os';
import { join } from 'node:path';
import test from 'node:test';
import { pruneInboundPayloads } from '../dist/inbound-payload-log.js';

function fixture(t) {
  const cwd = mkdtempSync(join(tmpdir(), 'inbound-payload-'));
  t.after(() => rmSync(cwd, { recursive: true, force: true }));
  const logger = new URL('../dist/inbound-payload-log.js', import.meta.url).href;
  return {
    dataDir: join(cwd, 'data'),
    dir: join(cwd, 'data', 'inbound-payloads'),
    record(value) {
      // Let the child drain the fire-and-forget write before inspecting the archive.
      execFileSync(process.execPath, ['--input-type=module', '-e', `
        import { recordInboundPayload } from ${JSON.stringify(logger)};
        recordInboundPayload({ type: 'message', text: 'sample' }, { cleanText: 'sample', mentions: [], hasValue: false });
      `], { cwd, env: { ...process.env, TWIN_LOG_INBOUND_PAYLOADS: value } });
    },
  };
}

test('unset, zero and invalid settings do not create an inbound archive', t => {
  const { dir, record } = fixture(t);
  for (const value of [undefined, '0', 'true', '1 ']) {
    record(value);
    assert.equal(existsSync(dir), false, `setting: ${value}`);
  }
});

test('explicit opt-in saves the raw activity and summary; disabling stops appends', t => {
  const { dir, record } = fixture(t);
  record('1');
  const [name] = readdirSync(dir);
  assert.match(name, /^inbound-\d{8}\.jsonl$/);
  const file = join(dir, name);
  const original = readFileSync(file, 'utf8');
  const row = JSON.parse(original);
  assert.deepEqual(row.activity, { type: 'message', text: 'sample' });
  assert.equal(row.parsed.cleanTextLen, 6);
  record(undefined);
  assert.deepEqual(readdirSync(dir), [name]);
  assert.equal(readFileSync(file, 'utf8'), original);
});

test('expiry without capture uses valid UTC filename dates and keeps the cutoff day', async t => {
  const { dataDir, dir } = fixture(t);
  t.mock.timers.enable({ apis: ['Date'], now: Date.parse('2024-03-15T23:59:59Z') });
  mkdirSync(dataDir);
  await pruneInboundPayloads(dataDir);
  assert.equal(existsSync(dir), false);
  mkdirSync(dir);
  const keep = [
    'inbound-20240301.jsonl', 'inbound-20240315.jsonl', 'inbound-20240316.jsonl',
    'inbound-20230229.jsonl', 'inbound-20240230.jsonl', 'inbound-20241301.jsonl',
    'inbound-20200101.jsonl.bak', 'other-20200101.jsonl',
  ];
  for (const name of [...keep, 'inbound-20240229.jsonl']) writeFileSync(join(dir, name), 'fixture');
  await pruneInboundPayloads(dataDir);
  assert.deepEqual(readdirSync(dir).sort(), keep.sort());
  t.mock.timers.tick(1000);
  await pruneInboundPayloads(dataDir);
  assert.equal(existsSync(join(dir, 'inbound-20240301.jsonl')), false);
});

test('expiry skips linked directories, linked files and nested archives', async t => {
  const { dataDir, dir } = fixture(t);
  const other = join(dataDir, 'other');
  mkdirSync(other, { recursive: true });
  const name = 'inbound-20000101.jsonl';
  const target = join(other, name);
  writeFileSync(target, 'keep');
  symlinkSync(other, dir, 'junction');
  await pruneInboundPayloads(dataDir);
  assert.equal(readFileSync(target, 'utf8'), 'keep');
  rmSync(dir);
  mkdirSync(dir);
  linkSync(target, join(dir, name));
  if (process.platform !== 'win32') symlinkSync(target, join(dir, 'inbound-20000102.jsonl'));
  const nested = join(dir, 'inbound-20000103.jsonl');
  mkdirSync(nested);
  writeFileSync(join(nested, name), 'nested');
  const before = readdirSync(dir).sort();
  await pruneInboundPayloads(dataDir);
  assert.deepEqual(readdirSync(dir).sort(), before);
  assert.equal(readFileSync(join(nested, name), 'utf8'), 'nested');
  assert.equal(readFileSync(target, 'utf8'), 'keep');
});
