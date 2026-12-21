// Copyright (c) Microsoft Corporation.
// Licensed under the MIT License.

const { mkdirSync, readFileSync, writeFileSync, renameSync, rmSync, existsSync, statSync } = require('node:fs');
const { join } = require('node:path');
const { createHash, randomUUID } = require('node:crypto');

function promoteHandbook(root, revision, initialRevision) {
  if (!/^[a-f0-9]{64}$/.test(revision)) throw new Error('Invalid handbook revision');
  const lock = join(root, 'publish.lock');
  mkdirSync(lock); // An overlapping publish fails, rather than racing the pointer.
  const temp = join(root, `active-${randomUUID()}.tmp`);
  try {
    const pack = join(root, 'releases', `${revision}.json`);
    if (statSync(pack).size > 16 * 1024 * 1024) throw new Error('Handbook exceeds 16 MiB');
    const bytes = readFileSync(pack);
    if (createHash('sha256').update(bytes).digest('hex') !== revision) throw new Error('Handbook checksum mismatch');
    const active = join(root, 'active.json');
    let previous = existsSync(active) ? JSON.parse(readFileSync(active, 'utf8')).revision : null;
    if (!previous) {
      if (!/^[a-f0-9]{64}$/.test(initialRevision ?? '')) throw new Error('Initial handbook revision is required');
      previous = initialRevision;
      const saved = join(root, 'releases', `${previous}.json`);
      if (!existsSync(saved)) throw new Error('Stage the currently deployed handbook from its checkout before the first promotion');
      if (createHash('sha256').update(readFileSync(saved)).digest('hex') !== previous) {
        throw new Error('Bundled rollback revision checksum mismatch');
      }
    }
    if (previous === revision) return { revision, previousRevision: previous, unchanged: true };
    writeFileSync(temp, JSON.stringify({ revision, previousRevision: previous }), { flag: 'wx' });
    renameSync(temp, active);
    return { revision, previousRevision: previous, unchanged: false };
  } finally {
    rmSync(temp, { force: true });
    rmSync(lock, { recursive: true });
  }
}
module.exports = { promoteHandbook };
