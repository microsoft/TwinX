import { parseArgs } from 'node:util';
import { reclaimLocalCliAssets } from '../dist/local-cli-reclaim.js';

const { values } = parseArgs({ options: { run: { type: 'string' }, apply: { type: 'boolean' } } });
if (!values.run) throw new Error('Use --run <one absolute retired evaluation directory>; add --apply after inspecting the preview.');
try {
  console.log(JSON.stringify(await reclaimLocalCliAssets(values.run, values.apply), null, 2));
} catch (error) {
  console.error(`CLI assets retained: ${error.stack ?? error}`);
  process.exitCode = 1;
}
