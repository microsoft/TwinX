// Copyright (c) Microsoft Corporation.
// Licensed under the MIT License.

import { execFileSync, spawn } from 'node:child_process';
import { dirname, resolve } from 'node:path';
import { fileURLToPath } from 'node:url';

const script = fileURLToPath(import.meta.url);
const cwd = dirname(dirname(script));
const MAX_STDERR_CAPTURE_CHARS = 64 * 1024;

async function localCliReady() {
  const { isCopilotCliInstalled } = await import('../dist/agent/sdk-manager.js');
  return isCopilotCliInstalled(cwd);
}

export function detectNpmAuthError(err) {
  const text = [err?.stderr, err?.stdout, err?.message]
    .filter(value => typeof value === 'string' && value.length > 0)
    .join('\n');
  if (!text) return null;
  if (
    /(?:^|[\s(:])E401(?=$|[\s):,;.])/.test(text) ||
    /\bnpm\s+(?:error|ERR!)\s+(?:code\s+E401|401\b)/i.test(text) ||
    /\b401\s+Unauthorized\b/i.test(text)
  ) {
    return 'E401';
  }
  if (
    /(?:^|[\s(:])E403(?=$|[\s):,;.])/.test(text) ||
    /\bnpm\s+(?:error|ERR!)\s+(?:code\s+E403|403\b)/i.test(text) ||
    /\b403\s+Forbidden\b/i.test(text)
  ) {
    return 'E403';
  }
  return null;
}

function formatNpmAuthError(code) {
  const reason = code === 'E403'
    ? 'access was denied (403 Forbidden)'
    : 'authentication failed (401 Unauthorized)';
  const action = code === 'E403'
    ? 'Verify your account has read access to that registry/feed and refresh credentials if needed, or rerun with an accessible registry/proxy via `npm_config_registry=<registry-url>` (if allowed by your network policy).'
    : 'Refresh your registry credentials (for example your feed credential helper or `npm login`), or rerun with an accessible registry/proxy via `npm_config_registry=<registry-url>` (if allowed by your network policy).';
  return [
    `npm ci failed with ${code}: ${reason} from your configured npm registry.`,
    'Check the active registry with `npm config get registry` (from `.npmrc` or `npm_config_registry`).',
    action,
  ].join('\n');
}

export async function runNpmCapturingStderr(
  args,
  { cwd: workDir, env = process.env, stderrStream = process.stderr, stdout = 'inherit' } = {},
) {
  const { resolveNpmInvocation } = await import('../../scripts/azure-deploy-common.mjs');
  const inv = resolveNpmInvocation(args, env, process.platform);
  await new Promise((resolvePromise, rejectPromise) => {
    const child = spawn(inv.file, inv.args, {
      cwd: workDir,
      env: inv.env,
      stdio: ['inherit', stdout, 'pipe'],
      shell: false,
      windowsHide: true,
      ...(inv.windowsVerbatimArguments ? { windowsVerbatimArguments: true } : {}),
    });
    let stderr = '';
    if (child.stderr) {
      child.stderr.setEncoding('utf8');
      child.stderr.on('data', chunk => {
        stderrStream?.write(chunk);
        stderr += chunk;
        if (stderr.length > MAX_STDERR_CAPTURE_CHARS) {
          stderr = stderr.slice(-MAX_STDERR_CAPTURE_CHARS);
        }
      });
    }
    child.once('error', err => {
      rejectPromise(new Error(`npm ${args.join(' ')} failed: ${err.message}`));
    });
    child.once('close', (code, signal) => {
      if (code === 0) {
        resolvePromise();
        return;
      }
      const reason = signal ? `signal ${signal}` : `exit ${code}`;
      const err = new Error(`npm ${args.join(' ')} failed (${reason})`);
      err.stderr = stderr;
      rejectPromise(err);
    });
  });
}

export async function setupLocal({
  nodeVersion = process.versions.node,
  npm = runNpmCapturingStderr,
  cliReady = localCliReady,
  exec = execFileSync,
  log = console.log,
} = {}) {
  if (Number(nodeVersion.split('.')[0]) < 24) {
    throw new Error(`Node.js ${nodeVersion} is too old. Install Node.js 24+ from https://nodejs.org/ and rerun npm run setup.`);
  }
  try {
    await npm(['ci', '--include=dev', '--include=optional'], { cwd });
  } catch (err) {
    const authCode = detectNpmAuthError(err);
    if (authCode) {
      throw new Error(formatNpmAuthError(authCode));
    }
    throw err;
  }
  await npm(['run', 'build'], { cwd });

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
