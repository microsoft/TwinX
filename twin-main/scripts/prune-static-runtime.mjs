import { fileURLToPath } from 'node:url';
import { dirname, join } from 'node:path';
import { pruneStaticRuntime } from './static-assets.mjs';

const here = dirname(fileURLToPath(import.meta.url));
const staticDir = process.argv[2] ?? join(here, '..', 'dist', 'web', 'static');

try {
  const assetHash = pruneStaticRuntime(staticDir);
  console.log(`prune-static-runtime: /_static/${assetHash}/ exact`);
} catch (err) {
  console.error(`prune-static-runtime: ${err.message}`);
  process.exit(1);
}
