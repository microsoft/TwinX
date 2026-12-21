// Copyright (c) Microsoft Corporation.
// Licensed under the MIT License.

// Copies src/web/static/, Monaco and the existing Markdown parser -> dist/web/static/ so the
// Express static middleware can serve the UI from the same relative path in
// dev (tsx) and prod (node dist/index.js).
//
// Cache-busting: after copying, stamp one hash of the complete static tree into
// every index-linked URL. Relative imports, Monaco workers/fonts, and Vite
// chunks inherit that versioned directory.
import { copyFileSync, cpSync, existsSync, mkdirSync, rmSync } from 'node:fs';
import { fileURLToPath } from 'node:url';
import { dirname, join } from 'node:path';
import { copyStaticSource, finalizeStaticAssets } from './static-assets.mjs';
import { buildHandbookSkill } from './build-handbook-skill.mjs';

const here = dirname(fileURLToPath(import.meta.url));
const root = join(here, '..');
const src = join(root, 'src', 'web', 'static');
const dst = join(root, 'dist', 'web', 'static');

if (!existsSync(src)) {
  console.error(`copy-static: source ${src} does not exist`);
  process.exit(1);
}
mkdirSync(dst, { recursive: true });
copyStaticSource(src, dst);
mkdirSync(join(dst, 'vendor'), { recursive: true });
copyFileSync(
  join(root, 'node_modules', 'marked', 'lib', 'marked.esm.js'),
  join(dst, 'vendor', 'marked.js'),
);
copyFileSync(join(root, 'node_modules', 'marked', 'LICENSE'), join(dst, 'vendor', 'marked-LICENSE.txt'));
rmSync(join(dst, 'vendor', 'teams-js.js'), { force: true });
rmSync(join(dst, 'style.css'), { force: true });
rmSync(join(dst, 'monaco', 'vs'), { recursive: true, force: true });
cpSync(
  join(root, 'node_modules', 'monaco-editor', 'min', 'vs'),
  join(dst, 'monaco', 'vs'),
  { recursive: true },
);
console.log(`copy-static: ${src} -> ${dst}`);
const handbook = buildHandbookSkill(root);
console.log(`copy-static: built twin-handbook skill (${handbook.count} chapters, rev=${handbook.revision.slice(0, 12)}) -> ${handbook.skillDir}`);
if (!process.argv.includes('--no-finalize')) {
  const assetHash = finalizeStaticAssets(dst, join(src, 'index.html'));
  console.log(`copy-static: stamped /_static/${assetHash}/`);
}
