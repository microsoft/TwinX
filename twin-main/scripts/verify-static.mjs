// Copyright (c) Microsoft Corporation.
// Licensed under the MIT License.

import { fileURLToPath } from 'node:url';
import { dirname, join } from 'node:path';
import { verifyStaticAssets } from './static-assets.mjs';

const here = dirname(fileURLToPath(import.meta.url));
const staticDir = process.argv[2] ?? join(here, '..', 'dist', 'web', 'static');

try {
  const { assetHash } = verifyStaticAssets(staticDir);
  console.log(`verify-static: /_static/${assetHash}/ exact`);
} catch (err) {
  console.error(`verify-static: ${err.message}`);
  process.exit(1);
}
