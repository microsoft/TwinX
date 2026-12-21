// Copyright (c) Microsoft Corporation.
// Licensed under the MIT License.

// Copy non-TS assets into dist/ after tsc compile.
import { copyFileSync, cpSync, existsSync, mkdirSync } from 'node:fs';
import { fileURLToPath } from 'node:url';
import { dirname, join } from 'node:path';
import { buildHandbook } from './build-handbook.mjs';
import { copyMonaco } from './copy-monaco.mjs';

const __filename = fileURLToPath(import.meta.url);
const __dirname = dirname(__filename);
const root = join(__dirname, '..');

const pairs = [
  [join(root, 'public'), join(root, 'dist', 'public')],
];

for (const [src, dst] of pairs) {
  if (!existsSync(src)) continue;
  mkdirSync(dst, { recursive: true });
  cpSync(src, dst, { recursive: true });
  console.log(`copied ${src} -> ${dst}`);
}

buildHandbook(join(root, 'dist', 'public', 'handbook', 'book.json'));
copyMonaco(join(root, 'dist', 'public'));
