import { execFileSync } from 'node:child_process';
import { dirname, resolve } from 'node:path';
import { fileURLToPath } from 'node:url';

const script = fileURLToPath(import.meta.url);
const cwd = dirname(dirname(script));

async function localCliReady() {
  const { isCopilotCliInstalled } = await import('../dist/agent/sdk-manager.js');
  return isCopilotCliInstalled(cwd);
}

export async function setupLocal({
  nodeVersion = process.versions.node,
  npm,
  cliReady = localCliReady,
  exec = execFileSync,
  log = console.log,
} = {}) {
  if (Number(nodeVersion.split('.')[0]) < 24) {
    throw new Error(`Node.js ${nodeVersion} is too old. Install Node.js 24+ from https://nodejs.org/ and rerun npm run setup.`);
  }
  const runNpm = npm ?? (await import('../../scripts/azure-deploy-common.mjs')).runNpm;
  runNpm(['ci', '--registry=https://registry.npmjs.org/', '--include=dev', '--include=optional'], { cwd });
  runNpm(['run', 'build'], { cwd });

  // login --check can repair a missing CLI. Validate the loader and platform package first.
  if (!await cliReady()) {
    throw new Error('Local Copilot CLI is missing or incompatible. Check platform support and optional dependencies, then rerun npm run setup.');
  }
  const env = { ...process.env };
  delete env.COPILOT_CLI_PATH;
  try {
    exec(process.execPath, ['dist/index.js', 'login', '--check'], { cwd, env, stdio: 'inherit' });
  } catch (err) {
    throw new Error(`Copilot login check failed: ${err.message}\nIf signed out, run node dist/index.js login, then retry node dist/index.js login --check.`);
  }
  log('Start from twin-main: node dist/index.js start');
  log('Open the printed Console URL (default http://127.0.0.1:7321).');
  log('For Relay sign-in after startup, run in another terminal: node dist/index.js auth login');
}

if (process.argv[1] && resolve(process.argv[1]) === script) {
  setupLocal().catch(err => {
    console.error(err.message);
    process.exitCode = 1;
  });
}
