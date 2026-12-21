// Copyright (c) Microsoft Corporation.
// Licensed under the MIT License.

import { fileURLToPath } from 'node:url';
import { dirname, join } from 'node:path';
import { finalizeStaticAssets } from './static-assets.mjs';

const here = dirname(fileURLToPath(import.meta.url));
const staticDir = join(here, '..', 'dist', 'web', 'static');
const indexTemplate = join(here, '..', 'src', 'web', 'static', 'index.html');
const assetHash = finalizeStaticAssets(staticDir, indexTemplate);

if (!assetHash) {
  console.error(`hash-static: index.html not found in ${staticDir}`);
  process.exit(1);
}
console.log(`hash-static: /_static/${assetHash}/`);
