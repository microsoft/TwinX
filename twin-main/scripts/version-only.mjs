// Read-only CI classifier. A failed classification runs normal UT; it never waives CI.
import { execFileSync } from 'node:child_process';
import { isDeepStrictEqual } from 'node:util';
import { appendFileSync } from 'node:fs';

const [base, head] = process.argv.slice(2);
if (![base, head].every(sha => /^[a-f0-9]{40}$/.test(sha ?? ''))) {
  throw new Error('Exact base and head SHAs required');
}
const git = (...args) => execFileSync('git', args, { encoding: 'utf8' });
const paths = ['twin-main/package-lock.json', 'twin-main/package.json'];
function versionOnly() {
  if (git('diff', '--name-only', base, head).trimEnd().split(/\r?\n/).sort().join('\n') !== paths.join('\n')) return false;
  if (git('diff', '--summary', base, head)) return false; // No renames, file modes or new files.
  let oldVersion, newVersion;
  for (const path of paths) {
    const beforeText = git('show', `${base}:${path}`);
    const afterText = git('show', `${head}:${path}`);
    const before = JSON.parse(beforeText), after = JSON.parse(afterText);
    oldVersion ??= before.version;
    newVersion ??= after.version;
    if (!/^(0|[1-9]\d*)\.(0|[1-9]\d*)\.(0|[1-9]\d*)$/.test(oldVersion)) return false;
    const [major, minor, patch] = oldVersion.split('.');
    if (newVersion !== `${major}.${minor}.${BigInt(patch) + 1n}` ||
        before.version !== oldVersion || after.version !== newVersion) return false;
    delete before.version;
    delete after.version;
    const lock = path.endsWith('package-lock.json');
    if (lock) {
      if (before.packages?.['']?.version !== oldVersion || after.packages?.['']?.version !== newVersion) return false;
      delete before.packages[''].version;
      delete after.packages[''].version;
    }
    if (!isDeepStrictEqual(before, after)) return false;
    // Require precisely the version lines, not JSON reformatting or hidden extra keys.
    const a = beforeText.split('\n'), b = afterText.split('\n');
    if (a.length !== b.length) return false;
    let changes = 0;
    for (let i = 0; i < a.length; i++) {
      if (a[i] === b[i]) continue;
      const line = /^(\s*"version":\s*")([^"]+)(",?\r?)$/.exec(a[i]);
      if (!line || line[2] !== oldVersion || b[i] !== `${line[1]}${newVersion}${line[3]}`) return false;
      changes++;
    }
    if (changes !== (lock ? 2 : 1)) return false;
  }
  return true;
}
const only = versionOnly();
console.log(`version_only=${only}`);
if (process.env.GITHUB_OUTPUT) appendFileSync(process.env.GITHUB_OUTPUT, `version_only=${only}\n`);
