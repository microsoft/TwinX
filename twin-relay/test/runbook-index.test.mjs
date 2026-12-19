import assert from 'node:assert/strict';
import { existsSync, readFileSync } from 'node:fs';
import { resolve } from 'node:path';
import test from 'node:test';

const repoRoot = resolve(import.meta.dirname, '..', '..');

test('core package.json descriptions use consistent TwinX terminology and README preview images exist', () => {
  for (const rel of ['twin-main/package.json', 'twin-relay/package.json', 'twin-identity-provider/package.json']) {
    const pkg = JSON.parse(readFileSync(resolve(repoRoot, rel), 'utf8'));
    assert.equal(typeof pkg.description, 'string', `${rel} must define description`);
    assert.match(pkg.description, /\bTwinX\b/, `${rel} description should reference TwinX`);
  }

  const readme = readFileSync(resolve(repoRoot, 'README.md'), 'utf8');
  const imgPaths = [
    ...Array.from(readme.matchAll(/!\[[^\]]*\]\((docs\/images\/[^)]+)\)/g), m => m[1]),
    ...Array.from(readme.matchAll(/src="(docs\/images\/[^"]+)"/g), m => m[1]),
  ];
  assert.ok(imgPaths.length >= 3, `Expected at least 3 README preview images, found ${imgPaths.length}`);
  for (const rel of imgPaths) {
    assert.equal(existsSync(resolve(repoRoot, rel)), true, `Missing README preview image: ${rel}`);
  }
});
