// Self-update orchestration for the local Twin agent.
//
// The portal "Update" button triggers a two-step chain on THIS machine.
// The local Console instead uses the verified, selected-channel installer below.
//
//   twin update    download + install the newly-promoted bundle, re-point the
//                  `twin` shim to it
//   twin restart   stop the running instance, then start the new bundle on the
//                  same data dir + port
//
// The HTTP handler that receives the request runs INSIDE the very process
// `twin restart` will kill, so the chain cannot run in-process. We spawn it
// DETACHED (it outlives the restart) and return immediately.
//
// Both launch builders below are pure and take their runtime inputs as
// parameters so they can be unit-tested without spawning anything.

import { spawn } from 'node:child_process';
import { dirname, delimiter } from 'node:path';
import { join } from 'node:path';
import { homedir } from 'node:os';
import { fileURLToPath } from 'node:url';
import { openSync, closeSync, writeFileSync, readFileSync, unlinkSync, existsSync, mkdtempSync, mkdirSync, renameSync, rmSync, writeSync, fstatSync, readSync } from 'node:fs';
import { isPidAlive } from './bots.js';
import type { UpdateMetadata, UpdatePhase } from './auto-update.js';
import { getLogger } from './log.js';
import { refreshWindowsRestartEnv } from './env/windows-env.js';

const log = getLogger('self-update');

export function automaticUpdateEntry(version: string): string {
  updateEnvironment({ version, relay: '' });
  return join(homedir(), '.twin', `twin-main-${version}`, 'dist', 'index.js');
}

type AutomaticInstallDependencies = { spawn?: typeof spawn; installRoot?: string; onPhase?: (phase: UpdatePhase, reason: string) => void };

async function installAutomaticUpdateWindows(candidate: UpdateMetadata, relayUrl: string, dataDir: string,
  dependencies: AutomaticInstallDependencies): Promise<void> {
  const root = dependencies.installRoot ?? join(homedir(), '.twin');
  const output = openSync(join(dataDir, 'auto-update.log'), 'a');
  let reader: number | undefined;
  let timer: NodeJS.Timeout | undefined;
  try {
    reader = openSync(join(dataDir, 'auto-update.log'), 'r');
    let offset = fstatSync(reader).size;
    let pending = '';
    let progressError: Error | undefined;
    const child = (dependencies.spawn ?? spawn)(process.execPath, [
      fileURLToPath(new URL('../scripts/automatic-install.mjs', import.meta.url)),
      '-NoProfile', '-ExecutionPolicy', 'Bypass', '-File',
      fileURLToPath(new URL('../scripts/automatic-install.ps1', import.meta.url)),
      '-Version', candidate.version, '-ExpectedSha256', candidate.sha256, '-InstallRoot', root,
      '-RelayUrl', relayUrl.replace(/^wss:/i, 'https:').replace(/^ws:/i, 'http:').replace(/\/+$/, ''),
      '-NodeExecutable', process.execPath, '-ExpectedNodeAbi', process.versions.modules,
    ], { detached: true, stdio: ['ignore', output, output], windowsHide: true });
    const buffer = Buffer.alloc(65_536);
    const pump = (): void => {
      try {
        const size = fstatSync(reader!).size;
        if (size < offset) throw new Error('Automatic installer log was truncated during installation');
        while (offset < size) {
          const count = readSync(reader!, buffer, 0, Math.min(buffer.length, size - offset), offset);
          if (!count) break;
          offset += count;
          pending += buffer.subarray(0, count).toString('utf8');
          const lines = pending.split(/\r?\n/);
          pending = (lines.pop() ?? '').slice(-65_536);
          for (const line of lines) {
            const marker = /^\[twin-auto-install (\d+)\] (waiting-install|reused|downloading|verifying|installing|preparing|installed)$/.exec(line);
            if (!marker || Number(marker[1]) !== child.pid) continue;
            const phase = marker[2] === 'reused' ? 'installed' : marker[2] as UpdatePhase;
            dependencies.onPhase?.(phase, marker[2] === 'reused' ? 'Reusing already verified package'
              : marker[2] === 'waiting-install' ? 'Waiting for another automatic installation'
              : `Automatic installer: ${marker[2]}`);
          }
        }
      } catch (error) { progressError = error as Error; }
    };
    timer = setInterval(pump, 250);
    timer.unref();
    await new Promise<void>((resolve, reject) => {
      child.once('error', reject);
      child.once('close', code => {
        pump();
        if (progressError) reject(progressError);
        else if (code === 0) resolve();
        else reject(new Error(`Automatic installer exited ${code}; see auto-update.log`));
      });
    });
    const installed = join(root, `twin-main-${candidate.version}`);
    if (!existsSync(join(installed, 'dist', 'index.js'))
      || readFileSync(join(installed, '.bundle-sha256'), 'utf8').trim() !== candidate.sha256
      || readFileSync(join(installed, '.bundle-node-abi'), 'utf8').trim() !== process.versions.modules
      || JSON.parse(readFileSync(join(installed, 'package.json'), 'utf8')).version !== candidate.version) {
      throw new Error('Automatic helper did not publish the requested verified installation');
    }
  } finally {
    if (timer) clearInterval(timer);
    if (reader !== undefined) closeSync(reader);
    closeSync(output);
  }
}

export async function installAutomaticUpdate(candidate: UpdateMetadata, relayUrl: string, dataDir: string,
  dependencies: AutomaticInstallDependencies = {}): Promise<void> {
  updateEnvironment({ version: candidate.version, relay: '' });
  if (process.platform === 'win32') return installAutomaticUpdateWindows(candidate, relayUrl, dataDir, dependencies);
  const root = dependencies.installRoot ?? join(homedir(), '.twin');
  const installedDir = join(root, `twin-main-${candidate.version}`);
  const publishLauncher = (): void => {
    const bin = join(root, 'bin');
    const launcher = join(bin, 'twin');
    const quote = (value: string): string => `'${value.replace(/'/g, `'\\''`)}'`;
    mkdirSync(bin, { recursive: true });
    const temporary = `${launcher}.${process.pid}.tmp`;
    try {
      writeFileSync(temporary, `#!/usr/bin/env bash\nif [ -z "\${TWIN_DATA_ROOT:-}" ]; then export TWIN_DATA_ROOT=${quote(join(root, 'data'))}; fi\nexec node ${quote(join(installedDir, 'dist', 'index.js'))} "$@"\n`, { mode: 0o755 });
      renameSync(temporary, launcher);
    } finally { if (existsSync(temporary)) unlinkSync(temporary); }
  };
  const reuse = (): boolean => {
    if (!existsSync(installedDir)) return false;
    const marker = join(installedDir, '.bundle-sha256');
    if (existsSync(marker) && readFileSync(marker, 'utf8').trim() === candidate.sha256
      && existsSync(join(installedDir, '.bundle-node-abi'))
      && readFileSync(join(installedDir, '.bundle-node-abi'), 'utf8').trim() === process.versions.modules
      && JSON.parse(readFileSync(join(installedDir, 'package.json'), 'utf8')).version === candidate.version) {
      publishLauncher();
      dependencies.onPhase?.('installed', 'Reusing already verified package');
      return true;
    };
    throw new Error('Candidate directory already exists without a matching verified hash; use the manual installer rather than overwrite another running bot');
  }
  const lock = join(root, 'auto-update-install.lock');
  let fd: number;
  try { fd = openSync(lock, 'wx'); }
  catch (error) {
    if ((error as NodeJS.ErrnoException).code !== 'EEXIST') throw error;
    const owner = Number(readFileSync(lock, 'utf8'));
    if (!Number.isInteger(owner) || owner <= 0 || isPidAlive(owner)) throw new Error('Another automatic installer is active; retry later');
    unlinkSync(lock);
    fd = openSync(lock, 'wx');
  }
  let output: number | undefined;
  let stageDir: string | undefined;
  try {
    writeFileSync(fd, String(process.pid));
    if (reuse()) return;
    stageDir = mkdtempSync(join(root, '.auto-update-'));
    output = openSync(join(dataDir, 'auto-update.log'), 'a');
    const relay = relayUrl.replace(/^wss:/i, 'https:').replace(/^ws:/i, 'http:').replace(/\/+$/, '');
    const script = fileURLToPath(new URL('../scripts/install.sh', import.meta.url));
    const env = {
      ...updateEnvironment({ version: candidate.version, relay }), TWIN_EXPECTED_SHA256: candidate.sha256,
      TWIN_AUTOMATIC: '1', TWIN_INSTALL_DIR: stageDir, PATH: `${dirname(process.execPath)}${delimiter}${process.env.PATH ?? ''}`,
    };
    await new Promise<void>((resolve, reject) => {
      const child = (dependencies.spawn ?? spawn)('bash', [script], { env, stdio: ['ignore', 'pipe', output], windowsHide: true });
      let pending = '';
      let progressError: Error | undefined;
      child.stdout?.on('data', (chunk: Buffer) => {
        try {
        writeSync(output!, chunk);
        pending += chunk.toString('utf8');
        const lines = pending.split(/\r?\n/);
        pending = lines.pop() ?? '';
        for (const line of lines) {
          const marker = /^\[twin-update\] (downloading|verifying|installing|preparing)$/.exec(line);
          if (marker) dependencies.onPhase?.(marker[1] as UpdatePhase, {
            downloading: 'Downloading candidate package',
            verifying: 'Verifying package SHA256',
            installing: 'Extracting and installing candidate package',
            preparing: 'Preparing native SQLite and Copilot runtime',
          }[marker[1]] ?? marker[1]);
        }
        } catch (error) { progressError = error as Error; }
      });
      child.once('error', reject);
      child.once('close', code => {
        if (progressError) reject(progressError);
        else if (code === 0) resolve();
        else reject(new Error(`Automatic installer exited ${code}; see auto-update.log`));
      });
    });
    if (readFileSync(join(stageDir, '.bundle-sha256'), 'utf8').trim() !== candidate.sha256
      || readFileSync(join(stageDir, '.bundle-node-abi'), 'utf8').trim() !== process.versions.modules
      || JSON.parse(readFileSync(join(stageDir, 'package.json'), 'utf8')).version !== candidate.version) {
      throw new Error('Prepared installation does not match the requested version/hash/Node ABI');
    }
    renameSync(stageDir, installedDir);
    stageDir = undefined;
    publishLauncher();
  } finally {
    try { if (stageDir) rmSync(stageDir, { recursive: true, force: true }); }
    finally {
      if (output !== undefined) closeSync(output);
      closeSync(fd);
      unlinkSync(lock);
    }
  }
}

export function triggerAutomaticRestart(target: SelfUpdateTarget, version: string, onFailure: (error: Error) => void): boolean {
  const output = openSync(join(target.dataDir, 'auto-update.log'), 'a');
  try {
    const child = spawn(process.execPath, [
      fileURLToPath(new URL('../scripts/auto-update-restart.mjs', import.meta.url)),
      automaticUpdateEntry(version), target.dataDir, String(target.port), version, target.botAppId ?? '',
      join(target.dataDir, 'auto-update-result.json'),
    ], { detached: true, stdio: ['ignore', output, output], env: refreshWindowsRestartEnv(process.env), windowsHide: true });
    child.once('error', onFailure);
    child.once('exit', code => { if (code !== 0) onFailure(new Error(`Automatic restart helper exited ${code}; see auto-update.log`)); });
    child.unref();
    if (!child.pid) throw new Error('Automatic restart helper did not start');
    return true;
  } finally { closeSync(output); }
}

function normalizeUpdateRelay(raw: string): string {
  const trimmed = raw.trim().replace(/^wss:/i, 'https:').replace(/^ws:/i, 'http:').replace(/\/+$/, '');
  const withScheme = /^https?:\/\//i.test(trimmed) ? trimmed : `https://${trimmed}`;
  let parsed: URL;
  try {
    parsed = new URL(withScheme);
  } catch {
    throw new Error(`Invalid relay URL: ${raw}`);
  }
  if (
    (parsed.protocol !== 'http:' && parsed.protocol !== 'https:')
    || parsed.username || parsed.password || parsed.search || parsed.hash
  ) {
    throw new Error(`Invalid relay URL: ${raw}`);
  }
  return withScheme;
}

/**
 * Resolve the HTTPS base URL `twin update` fetches installers from.
 * Precedence: `--relay` > `TWIN_RELAY` > configured bot `relayUrl` (exact target or
 * single shared origin across configured bots). Never falls back to an internal relay.
 */
export function resolveUpdateRelayUrl(opts: {
  flagRelay?: string;
  envRelay?: string;
  botRelayUrls?: string[];
}): string {
  const explicit = opts.flagRelay?.trim() || opts.envRelay?.trim();
  if (explicit) return normalizeUpdateRelay(explicit);
  const configured = [...new Set((opts.botRelayUrls ?? [])
    .map(url => url.trim())
    .filter(Boolean)
    .map(normalizeUpdateRelay))];
  if (configured.length === 1) return configured[0];
  if (configured.length > 1) {
    throw new Error(
      `Multiple configured relays found (${configured.join(', ')}). Pass --relay <https://your-relay>, set TWIN_RELAY, or select one bot with --bot <id>.`,
    );
  }
  throw new Error(
    'No relay URL configured. Pass --relay <https://your-relay>, set TWIN_RELAY, or specify --bot <id> for a configured bot.',
  );
}

/** Explicit versions use the installers' staged-bundle path, including reinstalls. */
export function updateEnvironment(opts: {
  version?: string; force?: boolean; relay: string;
}, baseEnv: NodeJS.ProcessEnv = process.env): NodeJS.ProcessEnv {
  if (opts.version !== undefined
    && (opts.version.trim() !== opts.version
      || !/^(0|[1-9]\d*)\.(0|[1-9]\d*)\.(0|[1-9]\d*)(?:-[0-9A-Za-z]+(?:[.-][0-9A-Za-z]+)*)?$/.test(opts.version))) {
    throw new Error('Invalid version. Use an exact version such as 0.6.76 (without a v prefix).');
  }
  return {
    ...baseEnv, TWIN_RELAY: opts.relay,
    ...(opts.version !== undefined ? { TWIN_FORCE: opts.version } : opts.force ? { TWIN_FORCE: '1' } : {}),
  };
}

export interface RestartLaunch {
  command: string;
  args: string[];
  env: NodeJS.ProcessEnv;
}

/**
 * Build the launch for `twin start` on a specific bot data dir + port.
 *
 * Reuses the CURRENT node executable + entry script (`process.argv[1]`). In the
 * self-update chain the `twin restart` process is ALREADY the freshly-installed
 * bundle (the shim was re-pointed by `twin update` before `restart` resolved),
 * so relaunching via its own script path boots the new bundle. Pure +
 * injectable for tests.
 */
export function buildRestartLaunch(opts: {
  dataDir: string;
  port?: number | null;
  force?: boolean;
  execPath?: string;
  scriptPath?: string;
  noOpen?: boolean;
  baseEnv?: NodeJS.ProcessEnv;
}): RestartLaunch {
  const execPath = opts.execPath ?? process.execPath;
  const scriptPath = opts.scriptPath ?? process.argv[1] ?? '';
  const args = [scriptPath, 'start', '--data', opts.dataDir];
  if (opts.port != null && Number.isFinite(opts.port) && opts.port > 0) {
    args.push('--port', String(opts.port));
  }
  if (opts.force) args.push('--force');
  const env: NodeJS.ProcessEnv = opts.baseEnv !== undefined
    ? { ...opts.baseEnv }
    : refreshWindowsRestartEnv(process.env);
  if (opts.noOpen !== false) env.TWIN_NO_OPEN = '1';
  return { command: execPath, args, env };
}

/** Build the launch for `twin start --onboard` against a data root. Pure + injectable for tests. */
export function buildOnboardLaunch(opts: {
  dataRoot: string;
  execPath?: string;
  scriptPath?: string;
  noOpen?: boolean;
  baseEnv?: NodeJS.ProcessEnv;
}): RestartLaunch {
  const execPath = opts.execPath ?? process.execPath;
  const scriptPath = opts.scriptPath ?? process.argv[1] ?? '';
  const args = [scriptPath, 'start', '--onboard', '--data-root', opts.dataRoot];
  const env: NodeJS.ProcessEnv = opts.baseEnv !== undefined
    ? { ...opts.baseEnv }
    : refreshWindowsRestartEnv(process.env);
  // Explicit single-bot env overrides would bypass `--onboard` root selection.
  delete env.TWIN_DATA_DIR;
  delete env.TWIN_BOT;
  if (opts.noOpen === true) env.TWIN_NO_OPEN = '1';
  else delete env.TWIN_NO_OPEN;
  return { command: execPath, args, env };
}

/** Launch a detached `twin start --onboard` process to add another bot on this machine. */
export async function triggerOnboardNewBot(
  target: { dataRoot: string; noOpen?: boolean },
  spawnFn: typeof spawn = spawn,
): Promise<{ pid: number | null }> {
  const launch = buildOnboardLaunch({ ...target, scriptPath: fileURLToPath(new URL('./index.js', import.meta.url)) });
  log.info('launching onboarding for a new bot', { dataRoot: target.dataRoot });
  try {
    const child = spawnFn(launch.command, launch.args, {
      detached: true,
      stdio: 'ignore',
      env: launch.env,
      windowsHide: true,
    });
    await new Promise<void>((resolve, reject) => {
      child.once('error', reject);
      child.once('spawn', resolve);
    });
    child.unref();
    return { pid: child.pid ?? null };
  } catch (err) {
    log.error('new-bot onboarding launch failed', { err: (err as Error).message });
    throw err;
  }
}

/** Restart this client after its HTTP response has finished; never update the bundle. */
export async function triggerSelfRestart(
  target: { dataDir: string; port: number },
  spawnFn: typeof spawn = spawn,
): Promise<void> {
  const launch = buildRestartLaunch({ ...target, scriptPath: fileURLToPath(new URL('./index.js', import.meta.url)) });
  launch.args[1] = 'restart';
  log.info('launching client restart', { dataDir: target.dataDir, port: target.port });
  try {
    const child = spawnFn(launch.command, launch.args, {
      detached: true,
      stdio: 'ignore',
      env: launch.env,
      windowsHide: true,
    });
    await new Promise<void>((resolve, reject) => {
      child.once('error', reject);
      child.once('spawn', resolve);
    });
    child.unref();
  } catch (err) {
    log.error('client restart launch failed', { err: (err as Error).message });
    throw err;
  }
}

/** Quote one argument for the target platform's shell (spaces in paths/URLs). */
function quoteArg(value: string, platform: NodeJS.Platform): string {
  if (platform === 'win32') {
    // cmd.exe: wrap in double quotes; drop stray inner double-quotes.
    return `"${value.replace(/"/g, '')}"`;
  }
  // POSIX sh: single-quote, escaping embedded single quotes.
  return `'${value.replace(/'/g, `'\\''`)}'`;
}

export interface ChainLaunch {
  command: string;
  args: string[];
}

/**
 * Build the DETACHED self-update chain `twin update ... && twin restart ...`.
 *
 * Resolved through the `twin` shim (NOT this process's script) precisely so the
 * SECOND command (`twin restart`) picks up the shim that the FIRST (`twin
 * update`) just re-pointed at the new bundle. On Windows we run it under
 * `cmd /c`; elsewhere under `sh -c`. Pure + injectable for tests.
 */
export function buildSelfUpdateChain(opts: {
  dataDir: string;
  port?: number | null;
  relayUrl?: string;
  platform?: NodeJS.Platform;
  twinBin?: string;
}): ChainLaunch {
  const platform = opts.platform ?? process.platform;
  const twin = opts.twinBin ?? 'twin';
  const q = (v: string): string => quoteArg(v, platform);
  const updateCmd = `${twin} update --data ${q(opts.dataDir)}${opts.relayUrl ? ` --relay ${q(opts.relayUrl)}` : ''}`;
  // Target the SAME bot by its data dir so restart hits exactly this instance
  // without a root scan. Omit `--force` so `twin restart` drains the running
  // SDK runtime via `POST /api/prepare-stop` before signaling, matching
  // `triggerSelfRestart`.
  const restartArgs = `restart --data ${q(opts.dataDir)}${
    opts.port != null && Number.isFinite(opts.port) && opts.port > 0 ? ` --port ${opts.port}` : ''
  }`;
  const chain = `${updateCmd} && ${twin} ${restartArgs}`;
  if (platform === 'win32') {
    return { command: 'cmd', args: ['/c', chain] };
  }
  return { command: 'sh', args: ['-c', chain] };
}

export interface SelfUpdateTarget {
  botAppId?: string;
  dataDir: string;
  port?: number | null;
  relayUrl?: string;
}

/**
 * Fire the detached `twin update && twin restart` chain for THIS instance and
 * return immediately. The chain outlives the restart that kills us, so the
 * caller (an HTTP handler) can 202 straight away. Never throws — logs + returns
 * the spawned pid (or null on spawn failure).
 *
 * `spawnFn` is injectable for tests (defaults to node's `spawn`).
 *
 * WINDOWS QUOTING: the chain string ALREADY quotes its args for the target
 * shell (see `buildSelfUpdateChain` -> `quoteArg`). We therefore spawn with
 * `windowsVerbatimArguments: true` so Node does NOT re-escape those embedded
 * double-quotes when composing the Win32 command line. Without it, cmd.exe
 * receives `--relay \"URL\"` / `--data \"DIR\"` and `twin` sees the quote
 * characters as part of the value (a malformed relay URL / data dir), so
 * `twin update` fails and the `&&` short-circuits before `twin restart` — the
 * update button 202s but nothing actually updates. The flag is ignored on
 * POSIX (where `sh -c <chain>` already passes the string through intact).
 */
export function triggerSelfUpdate(
  target: SelfUpdateTarget,
  spawnFn: typeof spawn = spawn,
  onFailure?: (error: Error) => void,
): { pid: number | null } {
  const { command, args } = buildSelfUpdateChain({
    dataDir: target.dataDir,
    port: target.port,
    relayUrl: target.relayUrl,
  });
  log.info('[self-update] launching detached update chain', {
    botAppId: target.botAppId?.slice(0, 8),
    dataDir: target.dataDir,
    root: dirname(target.dataDir),
    command,
  });
  try {
    const child = spawnFn(command, args, {
      detached: true,
      stdio: 'ignore',
      env: refreshWindowsRestartEnv(process.env),
      windowsHide: true,
      windowsVerbatimArguments: true,
    });
    child.on('error', (err) => {
      log.error('[self-update] chain spawn error', { err: (err as Error).message });
      onFailure?.(err);
    });
    child.on('exit', code => {
      if (code !== 0) {
        const error = new Error(`Manual update chain exited ${code}`);
        log.error('[self-update] chain failed', { error: error.message });
        onFailure?.(error);
      }
    });
    child.unref();
    return { pid: child.pid ?? null };
  } catch (err) {
    log.error('[self-update] failed to spawn update chain', { err: (err as Error).message });
    onFailure?.(err as Error);
    return { pid: null };
  }
}
