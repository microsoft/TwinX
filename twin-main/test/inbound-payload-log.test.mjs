import assert from 'node:assert/strict';
import { execFileSync } from 'node:child_process';
import { existsSync, mkdtempSync, readdirSync, readFileSync, rmSync } from 'node:fs';
import { tmpdir } from 'node:os';
import { join } from 'node:path';
import test from 'node:test';

function fixture(t) {
  const cwd = mkdtempSync(join(tmpdir(), 'inbound-payload-'));
  t.after(() => rmSync(cwd, { recursive: true, force: true }));
  const logger = new URL('../dist/inbound-payload-log.js', import.meta.url).href;
  return {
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

test('explicit opt-in saves the raw activity and summary; disabling preserves existing files', t => {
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
