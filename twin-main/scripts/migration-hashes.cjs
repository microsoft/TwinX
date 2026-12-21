// Copyright (c) Microsoft Corporation.
// Licensed under the MIT License.

const { createHash } = require('node:crypto');
const { readFileSync, writeFileSync, mkdirSync } = require('node:fs');
const { resolve } = require('node:path');
const ts = require('typescript');

function migrationHashes(source) {
  const file = ts.createSourceFile('db.ts', source.replace(/\r\n/g, '\n'), ts.ScriptTarget.Latest, true);
  const hashes = {};
  const descriptions = {};
  function visit(node) {
    if (ts.isObjectLiteralExpression(node)) {
      const property = name => node.properties.find(p =>
        ts.isPropertyAssignment(p) && p.name.getText(file) === name)?.initializer;
      const version = property('version');
      const description = property('description');
      const up = property('up');
      if (version && ts.isNumericLiteral(version) && description && ts.isStringLiteral(description)
        && up && (ts.isArrowFunction(up) || ts.isFunctionExpression(up))) {
        if (Object.hasOwn(hashes, version.text)) {
          throw new Error(`Duplicate migration v${version.text}: "${descriptions[version.text]}" and "${description.text}". Renumber the new migration.`);
        }
        descriptions[version.text] = description.text;
        hashes[version.text] = createHash('sha256').update(up.getText(file)).digest('hex');
      }
    }
    ts.forEachChild(node, visit);
  }
  visit(file);
  if (!Object.keys(hashes).length) throw new Error('No migration bodies found in db.ts');
  return hashes;
}

module.exports = { migrationHashes };

if (require.main === module) {
  const root = resolve(__dirname, '..');
  const hashes = migrationHashes(readFileSync(resolve(root, 'src', 'db.ts'), 'utf8'));
  mkdirSync(resolve(root, 'dist'), { recursive: true });
  writeFileSync(resolve(root, 'dist', 'db-migration-hashes.json'), `${JSON.stringify(hashes, null, 2)}\n`);
}
