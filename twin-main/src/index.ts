#!/usr/bin/env node
// Copyright (c) Microsoft Corporation.
// Licensed under the MIT License.

// CLI entry — subcommands:
//
//   start    Connect to the relay, run the orchestrator, expose local UI
//   migrate  Create / upgrade <data>/twin.db to the current schema
//   status   Print config + db version + token + relay probe
//
// Bots are identified by their AAD app id (`botAppId`), NOT the HTTP port. Each
// bot lives in `<root>/<botAppId>/`; the root is `--data-root` / `TWIN_DATA_ROOT`
// / `<cwd>/data`. `start` auto-selects the single bot, prompts (TTY) or errors
// (headless) when several exist, and boots an onboarding UI when the root is
// empty. The port defaults to 7321 and floats upward if taken — see `bots.ts`.

import './env/copilot-launcher.js';
import { Command } from 'commander';
import { resolve, join as pathJoin, delimiter as pathDelimiter, basename } from 'node:path';
import { readFileSync, unlinkSync, existsSync } from 'node:fs';
import { spawn } from 'node:child_process';
import { createInterface } from 'node:readline';
import { setTimeout as sleep } from 'node:timers/promises';
import { configureLogDir, createProcessErrorHandler, getLogger, log } from './log.js';
import { configureRepoDataDir, readConfig, readAutoStart, resolveConfigPaths, type ConfigPaths } from './config.js';
import { openUrlInBrowser } from './env/open-browser.js';
import { probeGsaConnectivityHint } from './env/gsa-hint.js';
import { openDb, migrate as migrateDb, SCHEMA_VERSION } from './db.js';
import { ConversationsRepo } from './repo/conversations.js';
import { findPackageRoot } from './agent/sdk-manager.js';
import { SELF_UPDATE_DISABLED_REASON } from './capabilities.js';
import { buildRestartLaunch } from './self-update.js';
import {
  decideGate,
  fetchWorkload,
  aggregateExit,
  type GateDecision,
  type TargetResult,
} from './workload-cli.js';
import {
  resolveDataRoot,
  migrateLegacyDirs,
  scanBots,
  selectBot,
  acquireBotLock,
  readRuntime,
  getLiveOwner,
  getLiveOwners,
  probePortOwner,
  waitForPortFree,
  isPidAlive,
  runtimePath,
  BotLockError,
  describeBots,
  clearRuntime,
  pickStartPort,
  preferredPort,
  type BotEntry,
  type RuntimeInfo,
} from './bots.js';

const blog = getLogger('boot');

/** Open the local portal in the default browser after boot.
 *
 *  Uses the actual bound port (callers pass `handle.port`) so the user lands on
 *  the right URL even when 7321 was busy and we fell back to 7322. Best-effort:
 *  spawn detached, swallow errors, never block boot. Suppressed by
 *  `TWIN_NO_OPEN=1` (set by the dev-loop restart script and any headless run).
 */
function maybeOpenPortal(port: number): void {
  if (process.env.TWIN_NO_OPEN === '1') return;
  const url = `http://127.0.0.1:${port}/`;
  // Small delay so the "ready" line + URL is visible in the console first —
  // the user can still read the address if the browser fails to open.
  setTimeout(() => {
    openUrlInBrowser(url, blog);
  }, 1200);
}

/** Single source of truth for the version string — the package.json. */
function readPackageVersion(): string {
  try {
    const pj = JSON.parse(readFileSync(resolve(findPackageRoot(), 'package.json'), 'utf8')) as {
      version?: string;
    };
    return pj.version ?? '0.0.0';
  } catch {
    return '0.0.0';
  }
}

process.on('unhandledRejection', createProcessErrorHandler(blog, 'unhandledRejection'));
process.on('uncaughtException', createProcessErrorHandler(blog, 'uncaughtException'));

function resolvePathsFor(port: number, dataOverride?: string): ConfigPaths {
  // Used by `migrate`/`status` for the simple explicit case. Precedence:
  // explicit --data > TWIN_DATA_DIR (legacy single-dir) > ./data/twin-<port>.
  const fromEnv =
    process.env.TWIN_DATA_DIR && process.env.TWIN_DATA_DIR.trim().length > 0
      ? process.env.TWIN_DATA_DIR
      : undefined;
  const dataDir = resolve(dataOverride ?? fromEnv ?? `./data/twin-${port}`);
  const paths = resolveConfigPaths(dataDir);
  configureRepoDataDir(paths.dataDir);
  configureLogDir(paths.logsDir);
  return paths;
}

interface StartTarget {
  paths: ConfigPaths;
  onboarding: boolean;
  rootDir?: string;
  botAppId?: string;
}

/**
 * Resolve which bot `start` should run. Escape hatches first (`--data`, then the
 * legacy `TWIN_DATA_DIR`), otherwise scan the data root, migrate any legacy
 * `twin-<port>` dirs, and select a bot (single / flag / interactive / error).
 */
async function resolveStartTarget(opts: {
  data?: string;
  dataRoot?: string;
  bot?: string;
  onboard?: boolean;
}): Promise<StartTarget> {
  // 1) Explicit bot data dir — bypasses root scan, migration, and selection.
  if (opts.data) {
    const paths = resolveConfigPaths(resolve(opts.data));
    return {
      paths,
      onboarding: false,
      ...(opts.dataRoot ? { rootDir: resolveDataRoot(opts.dataRoot) } : {}),
    };
  }
  // 2) Legacy TWIN_DATA_DIR env — honored as an explicit single-bot dir, but
  //    loudly, because it bypasses multi-bot root scanning.
  const legacyEnv = process.env.TWIN_DATA_DIR?.trim();
  if (legacyEnv) {
    log.warn('[boot] TWIN_DATA_DIR set — using it as an explicit single-bot dir; multi-bot root scan bypassed', {
      dir: legacyEnv,
    });
    return { paths: resolveConfigPaths(resolve(legacyEnv)), onboarding: false };
  }
  // 3) Root scan + select.
  const root = resolveDataRoot(opts.dataRoot);
  await migrateLegacyDirs(root);
  // 3a) Forced onboarding (`--onboard`): boot an UNCONFIGURED instance against
  //     the shared root so a NEW bot can be imported even when others already
  //     exist. Without this, selectBot would auto-pick the existing bot (1 bot)
  //     or prompt (N bots) and never expose the import UI. The /api/onboard
  //     handler re-homes this instance into <root>/<botAppId> on bundle upload.
  if (opts.onboard) {
    return { paths: resolveConfigPaths(resolve(root, '.onboarding')), onboarding: true, rootDir: root };
  }
  const bots = await scanBots(root);
  const sel = await selectBot({
    botFlag: opts.bot ?? process.env.TWIN_BOT,
    isTTY: !!process.stdin.isTTY,
    bots,
  });
  if (sel.onboarding) {
    // Boot unconfigured; logs land in a hidden staging dir until onboarding
    // re-homes us into <root>/<botAppId>/.
    return { paths: resolveConfigPaths(resolve(root, '.onboarding')), onboarding: true, rootDir: root };
  }
  return { paths: resolveConfigPaths(sel.bot.dataDir), onboarding: false, rootDir: root, botAppId: sel.bot.botAppId };
}

const program = new Command();
program
  .name('twin-main')
  .description('Local Twin agent connecting to the shared Azure relay')
  .enablePositionalOptions()
  .version(readPackageVersion());

program
  .command('local')
  .description('Run Twin locally with text input and captured results; no relay or Test Chat')
  .requiredOption('--data <dir>', 'new, non-existing run directory')
  .option('--port <number>', 'loopback port (0 chooses a free port)', Number, 0)
  .option('--model <id>', 'Copilot model (default: shipped Twin agent model)')
  .option('--timeout-ms <number>', 'maximum duration of one turn', Number, 120_000)
  .option('--disk-estimate-bytes <number>', 'expected new disk use for the startup capacity check', Number, 0)
  .option('--owner-context <mode>', 'eval owner identity visibility: on or off; permissions stay unchanged', 'on')
  .action(async (options: { data: string; port: number; model?: string; timeoutMs: number; ownerContext?: 'on' | 'off'; diskEstimateBytes: number }) => {
    try {
      const { startLocalRun } = await import('./local-run.js');
      const handle = await startLocalRun(options);
      let stopping = false;
      const stop = () => {
        if (stopping) return;
        stopping = true;
        void handle.close().then(() => process.exit(0)).catch(error => {
          blog.error('local shutdown failed', { stack: (error as Error).stack });
          process.exit(1);
        });
      };
      process.once('SIGINT', stop);
      process.once('SIGTERM', stop);
    } catch (error) {
      blog.error('local startup failed', { stack: (error as Error).stack });
      process.exitCode = 1;
    }
  });


program
  .command('start')
  .description('Connect to the relay, run the SDK orchestrator, expose the local HTTP API')
  .option('-p, --port <number>', 'preferred HTTP port (default: the port this bot bound last time, else 7321; floats upward if taken)', (v) => Number.parseInt(v, 10))
  .option('-d, --data <dir>', 'explicit bot data dir (bypasses root scan + selection)')
  .option('-r, --data-root <dir>', 'root dir holding per-bot data dirs (default: ./data or $TWIN_DATA_ROOT)')
  .option('-b, --bot <id>', 'botAppId (prefix ok) to run when several are configured (or $TWIN_BOT)')
  .option('--onboard', 'force-boot an unconfigured instance to import (onboard) a NEW bot, even if others already exist')
  .option('--all', 'start EVERY configured bot under the data root, each as a detached background process (skips ones already running)')
  .option('--force', 'steal the runtime lock even if another instance looks alive')
  .option('--az-cli', 'optional fallback: enable Azure CLI token source alongside native Microsoft sign-in')
  .option('--no-open', 'do not open the local portal in a browser after boot (same as TWIN_NO_OPEN=1)')
  .action(async (opts: { port?: number; data?: string; dataRoot?: string; bot?: string; onboard?: boolean; all?: boolean; force?: boolean; azCli?: boolean; open?: boolean }) => {
    if (opts.open === false) process.env.TWIN_NO_OPEN = '1';
    if (opts.all) {
      await startAll(opts);
      return;
    }
    const explicitPort = Number.isFinite(opts.port) && (opts.port ?? 0) > 0 ? (opts.port as number) : null;
    let target: StartTarget;
    try {
      target = await resolveStartTarget(opts);
    } catch (err) {
      log.error('[boot] bot selection failed', { err: (err as Error).message });
      // eslint-disable-next-line no-console
      console.error(`\n${(err as Error).message}\n`);
      process.exit(1);
      return;
    }
    configureRepoDataDir(target.paths.dataDir);
    configureLogDir(target.paths.logsDir);
    // No explicit --port: reuse the port this bot bound last time so a bot keeps
    // a stable URL across restarts instead of drifting with 7321's float.
    const port = explicitPort ?? preferredPort(target.paths.dataDir) ?? 7321;
    // Acquire the per-bot single-instance lock BEFORE doing heavy init so two
    // copies of the same bot can't both connect to the relay (double replies).
    if (!target.onboarding) {
      try {
        await acquireBotLock(target.paths.dataDir, target.botAppId, opts.force, [port]);
      } catch (err) {
        if (err instanceof BotLockError) {
          // Desktop shortcuts run this exact command, so "already running" is a
          // normal double-click, not an error: surface the live instance's
          // console instead of failing.
          if (err.info.port) {
            log.info('[boot] bot already running — opening its console', {
              dataDir: target.paths.dataDir,
              info: err.info,
            });
            // eslint-disable-next-line no-console
            console.log(`\n${target.botAppId ?? 'Bot'} is already running (pid ${err.info.pid}). Opening http://127.0.0.1:${err.info.port}/\n`);
            maybeOpenPortal(err.info.port);
            // Give the detached browser spawn time to fire before we exit.
            setTimeout(() => process.exit(0), 2500);
            return;
          }
          log.error('[boot] bot already running', { dataDir: target.paths.dataDir, info: err.info });
          // eslint-disable-next-line no-console
          console.error(`\n${err.message}\n`);
          process.exit(1);
          return;
        }
        throw err;
      }
    }

    log.info('[boot] starting twin-main', {
      preferredPort: port,
      dataDir: target.paths.dataDir,
      onboarding: target.onboarding,
      bot: target.botAppId?.slice(0, 8),
    });
    try {
      const { startServer } = await import('./server.js');
      const handle = await startServer({
        port,
        paths: target.paths,
        onboarding: target.onboarding,
        rootDir: target.rootDir,
        botAppId: target.botAppId,
        force: opts.force,
      });
      log.info('[boot] ready', { url: `http://127.0.0.1:${handle.port}` });
      // Auto-open the local portal in the default browser. We use the ACTUAL
      // bound port (handle.port) — it may differ from the preferred 7321 when
      // that's taken — so the user lands on the right URL even after a fallback.
      // Suppressed in the dev loop / headless via TWIN_NO_OPEN=1.
      maybeOpenPortal(handle.port);
    } catch (err) {
      if (!target.onboarding && readRuntime(target.paths.dataDir)?.pid === process.pid) clearRuntime(target.paths.dataDir);
      log.error('[boot] failed', { err: (err as Error).message });
      process.exit(1);
    }
  });

/**
 * `twin start --all`: bring up every configured bot under the data root.
 *
 * Foreground `start` hosts exactly ONE bot (the repo data dir and log dir are
 * process-global), so "all" necessarily means one detached process per bot —
 * the same spawn path `twin restart --all` uses. Unlike restart, this works off
 * the CONFIGURED bots, not the running ones, and never touches a live instance:
 * an already-running bot is skipped rather than force-stolen, because two
 * processes on one bot double every Teams reply.
 */
async function startAll(opts: { dataRoot?: string; force?: boolean }): Promise<void> {
  const root = resolveDataRoot(opts.dataRoot);
  const bots = await scanBots(root);
  if (bots.length === 0) {
    console.log(`No configured bots under ${root}. Run 'twin start --onboard' to add one.`);
    return;
  }
  const { ensureDaemonRunning } = await import('./daemon/client.js');
  await ensureDaemonRunning(root).catch(() => null);
  let started = 0;
  const assigned = new Set<number>();
  for (const b of bots) {
    const label = `${b.displayName || '(unnamed)'} [${b.botAppId.slice(0, 8)}]`;
    const live = await getLiveOwner(b.dataDir);
    if (live) {
      console.log(`  skipped ${label} — already running (pid ${live.pid}${live.port ? `, port ${live.port}` : ''}). Use 'twin restart' to recycle it.`);
      continue;
    }
    const port = await pickStartPort(preferredPort(b.dataDir), assigned);
    const pid = relaunchStart(b.dataDir, port, opts.force);
    console.log(`  started ${label} → pid ${pid ?? '(unknown)'}${port ? `, port ${port}` : ', port auto'}.`);
    started++;
    await sleep(300);
  }
  console.log(`Started ${started} of ${bots.length} configured bot(s) under ${root}.`);
}

/**
 * `twin autostart`: start the bots that opted in, invoked from the single
 * Startup-folder shortcut at Windows sign-in.
 *
 * Same spawn path as `start --all`, with two differences that matter at login:
 * only bots whose `local-overrides.json` sets `autoStart` are launched, and no
 * browser is opened — otherwise signing in would pop one console window per bot.
 */
async function autoStartBots(opts: { dataRoot?: string; delayMs?: number }): Promise<void> {
  // Give networking / the user's session a moment to settle before we start
  // connecting to the relay.
  const delay = opts.delayMs ?? 20_000;
  if (delay > 0) await sleep(delay);
  process.env.TWIN_NO_OPEN = '1';
  const root = resolveDataRoot(opts.dataRoot);
  const bots = await scanBots(root);
  const { ensureDaemonRunning } = await import('./daemon/client.js');
  if (bots.length > 0) await ensureDaemonRunning(root).catch(() => null);
  let started = 0;
  let enabled = 0;
  const assigned = new Set<number>();
  for (const b of bots) {
    const label = `${b.displayName || '(unnamed)'} [${b.botAppId.slice(0, 8)}]`;
    if (!(await readAutoStart(resolveConfigPaths(b.dataDir)))) continue;
    enabled++;
    const live = await getLiveOwner(b.dataDir);
    if (live) {
      console.log(`  skipped ${label} — already running (pid ${live.pid}).`);
      continue;
    }
    const port = await pickStartPort(preferredPort(b.dataDir), assigned);
    const pid = relaunchStart(b.dataDir, port);
    console.log(`  started ${label} → pid ${pid ?? '(unknown)'}${port ? `, port ${port}` : ', port auto'}.`);
    started++;
    await sleep(300);
  }
  console.log(`Auto-start: ${started} started, ${enabled} enabled of ${bots.length} configured bot(s) under ${root}.`);
}


/**
 * Resolve an EXISTING bot's data dir for `auth`/`status` (no interactive
 * prompt, no onboarding). Returns null when the root has no bots.
 */
async function resolveExistingBotDir(opts: {
  data?: string;
  dataRoot?: string;
  bot?: string;
}): Promise<{ paths: ConfigPaths; botAppId?: string } | null> {
  if (opts.data) return { paths: resolveConfigPaths(resolve(opts.data)) };
  const legacy = process.env.TWIN_DATA_DIR?.trim();
  if (legacy) return { paths: resolveConfigPaths(resolve(legacy)) };
  const root = resolveDataRoot(opts.dataRoot);
  const bots = await scanBots(root);
  if (bots.length === 0) return null;
  const flag = opts.bot ?? process.env.TWIN_BOT;
  let bot: BotEntry | undefined;
  if (flag) {
    const sel = await selectBot({ botFlag: flag, isTTY: false, bots });
    if (!sel.onboarding) bot = sel.bot;
  } else if (bots.length === 1) {
    bot = bots[0];
  } else {
    throw new Error(`multiple bots configured — pass --bot <id>. Known bots: ${describeBots(bots)}`);
  }
  if (!bot) return null;
  return { paths: resolveConfigPaths(bot.dataDir), botAppId: bot.botAppId };
}

program
  .command('autostart')
  .description('start every bot whose autoStart flag is set (run at Windows sign-in)')
  .option('-r, --data-root <dir>', 'root dir holding per-bot data dirs')
  .option('--delay <ms>', 'wait before launching, so the network is up', (v) => Number.parseInt(v, 10))
  .option('--now', 'skip the startup delay')
  .action(async (opts: { dataRoot?: string; delay?: number; now?: boolean }) => {
    await autoStartBots({ dataRoot: opts.dataRoot, delayMs: opts.now ? 0 : opts.delay });
  });

program
  .command('auth')
  .description('Azure Relay authentication helpers (separate from GitHub Copilot CLI `twin login`)')
  .argument('<action>', 'login')
  .option('-p, --port <number>', 'HTTP port of the running twin service (default: from runtime.json)', (v) => Number.parseInt(v, 10))
  .option('-r, --data-root <dir>', 'root dir holding per-bot data dirs')
  .option('-b, --bot <id>', 'botAppId (prefix ok) when several are configured (or $TWIN_BOT)')
  .action(async (action: string, opts: { port?: number; dataRoot?: string; bot?: string }) => {
    if (action !== 'login') {
      console.error(`unknown auth action '${action}' (expected: login)`);
      process.exit(1);
    }
    // Prefer an explicit --port; otherwise discover the live port from the
    // selected bot's runtime.json (the bot may have floated off 7321).
    let port = opts.port && opts.port > 0 ? opts.port : undefined;
    if (!port) {
      try {
        const target = await resolveExistingBotDir(opts);
        const rt = target ? readRuntime(target.paths.dataDir) : null;
        if (rt?.port) port = rt.port;
      } catch (err) {
        console.error((err as Error).message);
        process.exit(1);
      }
    }
    port = port ?? 7321;
    const url = `http://127.0.0.1:${port}/api/auth/login`;
    console.log(`Triggering interactive sign-in via ${url} ...`);
    console.log('(a browser window may open — complete sign-in there)');
    try {
      const resp = await fetch(url, { method: 'POST', headers: { Accept: 'application/json' } });
      const body = (await resp.json()) as { ok?: boolean; error?: string; status?: { authPath?: string } };
      if (resp.ok && body.ok) {
        console.log(`signed in (path: ${body.status?.authPath ?? 'unknown'})`);
      } else {
        console.error(`sign-in failed: ${body.error ?? resp.statusText}`);
        process.exit(1);
      }
    } catch (err) {
      console.error(`could not reach the local service on port ${port}: ${(err as Error).message}`);
      console.error('Is `twin start` running?');
      process.exit(1);
    }
  });

const daemonCmd = program
  .command('daemon', { hidden: true })
  .description('Internal/advanced per-dataRoot daemon controls (status | stop)');

daemonCmd
  .command('status', { isDefault: true })
  .description('Show live daemon and bot diagnostics for this data root')
  .option('-r, --data-root <dir>', 'root dir holding per-bot data dirs')
  .action(async (opts: { dataRoot?: string }) => {
    const root = resolveDataRoot(opts.dataRoot);
    const { DaemonClient } = await import('./daemon/client.js');
    const client = new DaemonClient(root);
    if (!(await client.isAlive())) {
      console.log(`twin-daemon is not running for ${root}`);
      return;
    }
    const diag = await client.getDiagnostics();
    console.log(JSON.stringify(diag, null, 2));
  });

daemonCmd
  .command('stop')
  .description('Stop this data root’s background daemon (running bots stay up)')
  .option('-r, --data-root <dir>', 'root dir holding per-bot data dirs')
  .action(async (opts: { dataRoot?: string }) => {
    const root = resolveDataRoot(opts.dataRoot);
    const { DaemonClient } = await import('./daemon/client.js');
    const client = new DaemonClient(root);
    if (!(await client.isAlive())) {
      console.log(`twin-daemon is not running for ${root}`);
      return;
    }
    await client.shutdown();
    console.log(`twin-daemon stopped for ${root}`);
  });

program
  .command('install-cli')
  .description('Install the optional @github/copilot CLI into this package (idempotent)')
  .action(async () => {
    const {
      ensureCopilotCli,
      formatInstallFailureGuidance,
      getLastInstallError,
      isCopilotCliInstalled,
      findPackageRoot: pr,
    } = await import('./agent/sdk-manager.js');
    const root = pr();
    if (isCopilotCliInstalled(root)) {
      console.log(`@github/copilot already installed in ${root}`);
      return;
    }
    console.log('Installing @github/copilot CLI (~265 MB, one-time)...');
    const ok = await ensureCopilotCli(root);
    if (ok) {
      console.log('done');
    } else {
      const fail = getLastInstallError();
      if (fail) {
        const detail = fail.stderr || (fail.npmCode ? `npm error (${fail.npmCode})` : 'Copilot CLI installation failed');
        console.error(`Error: ${detail}`);
        console.error(`Hint: ${formatInstallFailureGuidance(fail)}`);
      } else {
        console.error('install failed — it will be retried on first Copilot session');
      }
      process.exit(1);
    }
  });

program
  .command('login')
  .description('Sign in or check the bundled @github/copilot CLI (GitHub Copilot; separate from Relay `twin auth login`)')
  .option('--check', 'check whether Copilot CLI is already authenticated without starting sign-in')
  .option('--host <url>', 'GitHub host URL (for example https://your-tenant.ghe.com)')
  .option('--device-code', 'use the GitHub OAuth device code flow')
  .option('--web-flow', 'use the local browser (web) flow')
  .action(async (opts: { check?: boolean; host?: string; deviceCode?: boolean; webFlow?: boolean }) => {
    const { requireCopilotCli, resolveCopilotCliPath } = await import('./agent/sdk-manager.js');
    if (opts.check) {
      const { CopilotClient, RuntimeConnection } = await import('@microsoft/copilot-sdk');
      const { twinCopilotClientInfo } = await import('./version.js');
      let client: InstanceType<typeof CopilotClient> | undefined;
      try {
        await requireCopilotCli();
        const cliPath = process.env.COPILOT_CLI_PATH || resolveCopilotCliPath();
        client = new CopilotClient({
          mode: 'coding-agent',
          runtime: RuntimeConnection.forSpawnedStdio({ path: cliPath }),
          observability: { logLevel: 'warning' },
          clientInfo: twinCopilotClientInfo(),
        });
        await client.start();
        const auth = await client.getAuthStatus();
        await client.stop().catch(() => client?.forceStop());
        if (auth.isAuthenticated) {
          console.log(auth.statusMessage || auth.login || 'authenticated');
          process.exit(0);
        }
        console.error(auth.statusMessage || 'Not authenticated');
        process.exit(1);
      } catch (err) {
        await client?.forceStop().catch(() => {});
        console.error(err instanceof Error ? err.message : String(err));
        process.exit(1);
      }
    }

    try {
      await requireCopilotCli();
      const cliPath = process.env.COPILOT_CLI_PATH || resolveCopilotCliPath();
      const args = ['login'];
      if (opts.host) args.push('--host', opts.host);
      if (opts.deviceCode) args.push('--device-code');
      if (opts.webFlow) args.push('--web-flow');
      const child = spawn(cliPath, args, { stdio: 'inherit' });
      const code = await new Promise<number>((resolveCode, rejectCode) => {
        child.once('error', rejectCode);
        child.once('exit', (exitCode, signal) => resolveCode(exitCode ?? (signal ? 1 : 0)));
      });
      process.exit(code);
    } catch (err) {
      console.error(err instanceof Error ? err.message : String(err));
      process.exit(1);
    }
  });

program
  .command('migrate')
  .description('Create / upgrade <data>/twin.db to the current schema')
  .option('-p, --port <number>', 'HTTP port (used to derive default --data dir)', (v) => Number.parseInt(v, 10), 7321)
  .option('-d, --data <dir>', 'data directory (defaults to ./data/twin-<port>)')
  .action((opts: { port: number; data?: string }) => {
    const port = Number.isFinite(opts.port) && opts.port > 0 ? opts.port : 7321;
    const paths = resolvePathsFor(port, opts.data);
    const db = openDb(paths.dbPath);
    const result = migrateDb(db);
    console.log(`db at ${paths.dbPath}`);
    console.log(`config at ${paths.configPath}`);
    if (result.applied.length === 0) {
      console.log(`already at schema version ${result.fromVersion}`);
    } else {
      console.log(`migrated ${result.fromVersion} -> ${result.toVersion} (applied: ${result.applied.join(', ')})`);
    }
    db.close();
  });

program
  .command('status')
  .description('Print config, db version, runtime lock, and quick relay probe')
  .option('-p, --port <number>', 'HTTP port (legacy; derives ./data/twin-<port>)', (v) => Number.parseInt(v, 10), 7321)
  .option('-d, --data <dir>', 'explicit bot data dir')
  .option('-r, --data-root <dir>', 'root dir holding per-bot data dirs')
  .option('-b, --bot <id>', 'botAppId (prefix ok) when several are configured (or $TWIN_BOT)')
  .action(async (opts: { port: number; data?: string; dataRoot?: string; bot?: string }) => {
    // Multi-bot overview: when no single bot is pinned and several are
    // configured, list them all with their running state instead of erroring.
    if (!opts.data && !opts.bot && !process.env.TWIN_BOT && !process.env.TWIN_DATA_DIR) {
      const root = resolveDataRoot(opts.dataRoot);
      const bots = await scanBots(root);
      if (bots.length > 1) {
        console.log(`data-root:      ${root}`);
        console.log(`bots:           ${bots.length}`);
        for (const b of bots) {
          const info = await getLiveOwner(b.dataDir);
          const state = info ? `running (pid ${info.pid}, port ${info.port ?? 'binding'})` : 'stopped';
          console.log(`  - ${(b.displayName || '(unnamed)').padEnd(24)} ${b.botAppId.slice(0, 8)}  ${state}`);
        }
        console.log(`\nPass --bot <id> for full config/db/relay details on one bot.`);
        return;
      }
    }

    let resolved: { paths: ConfigPaths; botAppId?: string } | null;
    try {
      resolved = await resolveExistingBotDir(opts);
    } catch (err) {
      console.error((err as Error).message);
      process.exit(1);
      return;
    }
    if (!resolved) {
      // No bot is onboarded yet (the data root has no configured bot dir).
      // Report the REAL data root that `start` uses — not the legacy
      // `<cwd>/data/twin-<port>` fallback, which ignores TWIN_DATA_ROOT and
      // points at a dir that doesn't exist. Surface the `.onboarding` staging
      // dir too if an onboarding instance is currently running there.
      const root = resolveDataRoot(opts.dataRoot);
      console.log(`data-root:      ${root}`);
      const onboardingPaths = resolveConfigPaths(resolve(root, '.onboarding'));
      const ort = readRuntime(onboardingPaths.dataDir);
      if (ort) {
        console.log(`runtime:        pid ${ort.pid}, port ${ort.port ?? '(binding)'}, host ${ort.host} (onboarding)`);
      } else {
        console.log(`runtime:        (not running)`);
      }
      console.log(`config:         (no bot configured — run \`twin start\`, then import a bundle to onboard one at ${root}\\<botAppId>)`);
      return;
    }
    const paths: ConfigPaths = resolved.paths;
    console.log(`data-dir:       ${paths.dataDir}`);
    console.log(`config-file:    ${paths.configPath}`);
    const rt = readRuntime(paths.dataDir);
    if (rt) {
      console.log(`runtime:        pid ${rt.pid}, port ${rt.port ?? '(binding)'}, host ${rt.host}`);
    } else {
      console.log(`runtime:        (not running)`);
    }
    const cfg = await readConfig(paths);
    if (!cfg) {
      console.log(`config:         (not configured — POST a bundle to /api/onboard)`);
      return;
    }
    console.log(`bot-app-id:     ${cfg.botAppId}`);
    console.log(`owner:          ${cfg.ownerUpn} (oid ${cfg.ownerOid})`);
    console.log(`relay-url:      ${cfg.relayUrl}`);
    console.log(`aad-tenant:     ${cfg.aadTenantId}`);
    console.log(`aad-audience:   ${cfg.aadAudience}`);
    console.log(`db-path:        ${paths.dbPath}`);

    try {
      const db = openDb(paths.dbPath);
      const version = db.pragma('user_version', { simple: true });
      console.log(`db-version:     ${version} (expected ${SCHEMA_VERSION})`);
      const convs = new ConversationsRepo(db).list();
      console.log(`conversations:  ${convs.length}`);
      db.close();
    } catch (err) {
      console.log(`db:             FAIL ${(err as Error).message}`);
    }

    const httpsUrl = cfg.relayUrl.replace(/^wss:/, 'https:').replace(/^ws:/, 'http:');
    try {
      const res = await fetch(`${httpsUrl}/api/health`);
      const body = await res.json().catch(() => ({}));
      console.log(`relay-health:   ${res.status} ${JSON.stringify(body)}`);
    } catch (err) {
      console.log(`relay-health:   FAIL ${(err as Error).message}`);
      const gsa = await probeGsaConnectivityHint();
      if (gsa.hint) {
        console.log(`network-hint:   ${gsa.hint}`);
      }
    }
  });

program
  .command('update [version]')
  .description('Disabled in source-only TwinX (use `upgrade --from <zip>` or upgrade from Git source)')
  .option('--version <version>', 'exact bundle version to install (alternative to the positional version)')
  .option('--relay <url>', 'relay base URL to fetch the installer from (default: from TWIN_RELAY or configured bot)')
  .option('-d, --data <dir>', 'explicit bot data dir (used to read the configured relay)')
  .option('-r, --data-root <dir>', 'root dir holding per-bot data dirs (used to read the configured relay)')
  .option('-b, --bot <id>', 'botAppId (prefix ok) whose config supplies the relay URL')
  .option('--force', 'reinstall even if already on the published version (exact versions always reinstall)')
  .action(async () => {
    program.error(SELF_UPDATE_DISABLED_REASON);
  });

program
  .command('upgrade')
  .description('Upgrade twin-main offline from a local .zip produced by `npm run pack:client`')
  .requiredOption('--from <zipPath>', 'local path to the twin-main-<version>.zip archive (remote URLs are rejected)')
  .option('--sha256 <hex>', 'expected 64-character SHA-256 hex digest of the .zip archive')
  .option('--install-root <dir>', 'directory holding versioned installs (default: ~/.twin)')
  .option('-r, --data-root <dir>', 'root dir holding per-bot data dirs (passed to restart)')
  .option('--force', 'reinstall even if already at the same version or target dir exists')
  .option('--allow-downgrade', 'allow installing an older version than the currently running build')
  .option('--no-restart', 'install into the versioned directory without restarting running instances')
  .option('--no-idle-check', 'skip the --if-idle guard when restarting running instances')
  .action(async (opts: {
    from: string;
    sha256?: string;
    installRoot?: string;
    dataRoot?: string;
    force?: boolean;
    allowDowngrade?: boolean;
    restart?: boolean;
    idleCheck?: boolean;
  }) => {
    const { upgradeFromLocalZip } = await import('./local-upgrade.js');
    try {
      const result = await upgradeFromLocalZip({
        from: opts.from,
        sha256: opts.sha256,
        installRoot: opts.installRoot,
        dataRoot: opts.dataRoot,
        currentVersion: readPackageVersion(),
        force: opts.force,
        allowDowngrade: opts.allowDowngrade,
        restart: opts.restart,
        ifIdle: opts.idleCheck,
      });
      if (result.restartStatus === 'busy') {
        process.exit(3);
      }
    } catch (err) {
      console.error((err as Error).message);
      process.exit(1);
    }
  });

/** A live Twin instance discovered under the data root. */
interface RunningInstance {
  /** Configured bot (absent for an unconfigured `.onboarding` instance). */
  entry?: BotEntry;
  dataDir: string;
  info: RuntimeInfo;
  owners?: RuntimeInfo[];
  label: string;
}

/**
 * Enumerate live instances started under `root` (.twin\data): every configured
 * bot dir plus the unconfigured `.onboarding` staging dir. "Live" = the runtime
 * lock or remembered port is held by a verified Twin process (see getLiveOwners).
 * We only ever look inside this data root, so `twin stop` never touches unrelated processes.
 */
async function listRunning(root: string): Promise<RunningInstance[]> {
  const out: RunningInstance[] = [];
  const bots = await scanBots(root);
  for (const b of bots) {
    const owners = await getLiveOwners(b.dataDir);
    if (owners.length > 0) out.push({ entry: b, dataDir: b.dataDir, info: owners[0], owners, label: `${b.displayName || '(unnamed)'} [${b.botAppId.slice(0, 8)}]` });
  }
  const onboardingDir = resolve(root, '.onboarding');
  const oOwners = await getLiveOwners(onboardingDir);
  if (oOwners.length > 0) out.push({ dataDir: onboardingDir, info: oOwners[0], owners: oOwners, label: '(onboarding)' });
  return out;
}

function matchRunning(running: RunningInstance[], flag: string): RunningInstance[] {
  const f = flag.toLowerCase();
  return running.filter(
    (r) =>
      !!r.entry &&
      (r.entry.botAppId.toLowerCase() === f ||
        r.entry.botAppId.toLowerCase().startsWith(f) ||
        (r.entry.displayName && r.entry.displayName.toLowerCase() === f)),
  );
}

/** Interactive picker for `twin stop` when several instances are running. */
function promptStop(running: RunningInstance[]): Promise<RunningInstance[]> {
  const rl = createInterface({ input: process.stdin, output: process.stdout });
  // eslint-disable-next-line no-console
  console.log('Running Twin instances:');
  running.forEach((r, i) => {
    // eslint-disable-next-line no-console
    console.log(`  [${i + 1}] ${r.label}  pid ${r.info.pid}, port ${r.info.port ?? '(binding)'}`);
  });
  // eslint-disable-next-line no-console
  console.log('  [a] all');
  return new Promise<RunningInstance[]>((resolveP, reject) => {
    const ask = (): void => {
      rl.question(`Stop which? [1-${running.length} / a / q to cancel]: `, (answer) => {
        const a = answer.trim().toLowerCase();
        if (a === 'q' || a === '') {
          rl.close();
          resolveP([]);
          return;
        }
        if (a === 'a' || a === 'all') {
          rl.close();
          resolveP(running);
          return;
        }
        const n = Number.parseInt(a, 10);
        if (Number.isInteger(n) && n >= 1 && n <= running.length) {
          rl.close();
          resolveP([running[n - 1]]);
        } else {
          // eslint-disable-next-line no-console
          console.log('  invalid choice — try again (or q to cancel).');
          ask();
        }
      });
    };
    rl.on('SIGINT', () => {
      rl.close();
      reject(new Error('cancelled'));
    });
    ask();
  });
}

/**
 * Drain the owned SDK runtimes before signaling: Windows SIGTERM cannot run
 * the server's cleanup handlers. Older servers retain their previous stop path.
 */
async function stopOne(t: RunningInstance, force?: boolean): Promise<void> {
  const { pid } = t.info;
  const stopStartedAt = Date.now();
  // eslint-disable-next-line no-console
  console.log(`Stopping ${t.label} (pid ${pid})...`);
  if (!force && t.info.port && isPidAlive(pid)) {
    let response: Response;
    try {
      response = await fetch(`http://127.0.0.1:${t.info.port}/api/prepare-stop`, {
        method: 'POST', headers: { 'content-type': 'application/json' },
        body: JSON.stringify({ pid }), signal: AbortSignal.timeout(60_000),
      });
      if (response.status === 503
        && (await response.clone().json() as { error?: string }).error === 'UPDATE_RESTARTING') {
        // Old update middleware masks unknown POST routes; OPTIONS still reveals their absence.
        const capability = await fetch(`http://127.0.0.1:${t.info.port}/api/prepare-stop`, {
          method: 'OPTIONS', signal: AbortSignal.timeout(5000),
        });
        if (capability.status === 404) response = capability;
      }
    } catch (error) {
      if (isPidAlive(pid)) throw new Error(`Could not prepare pid ${pid} for stop; it was not signaled. Use --force only to accept unclean termination.`, { cause: error });
      return;
    }
    if (response.status === 404) {
      console.warn('  Older client has no graceful-stop API; using its legacy stop behavior.');
    } else {
      const result = await response.json() as { ok?: boolean; pid?: number; error?: string };
      if (!response.ok || result.ok !== true || result.pid !== pid) {
        throw new Error(`Runtime cleanup for pid ${pid} did not complete (${result.error ?? response.status}); it was not signaled.`);
      }
    }
  }
  try {
    process.kill(pid, force ? 'SIGKILL' : 'SIGTERM');
  } catch (err) {
    const code = (err as NodeJS.ErrnoException).code;
    if (code === 'ESRCH') {
      // eslint-disable-next-line no-console
      console.log('  already exited.');
    } else {
      // eslint-disable-next-line no-console
      console.error(`  could not signal pid ${pid}: ${(err as Error).message}`);
    }
  }
  // Wait up to ~6s for a graceful exit, then SIGKILL.
  for (let i = 0; i < 30 && isPidAlive(pid); i++) {
    await sleep(200);
    if (i === 24 && isPidAlive(pid) && !force) {
      try {
        process.kill(pid, 'SIGKILL');
      } catch {
        /* ignore */
      }
    }
  }
  // Sweep a stale lock the dead process left behind (Windows path), including
  // a divergent runtime.json entry that still pointed at the port we just stopped.
  if (!isPidAlive(pid)) {
    const rt = readRuntime(t.dataDir);
    if (rt && (rt.pid === pid || (t.info.port != null && rt.port === t.info.port && rt.startedAt <= stopStartedAt))) {
      try {
        unlinkSync(runtimePath(t.dataDir));
      } catch {
        /* already gone */
      }
    }
    // eslint-disable-next-line no-console
    console.log('  stopped.');
  } else {
    // eslint-disable-next-line no-console
    console.error(`  pid ${pid} is still alive — stop it manually.`);
  }
}

// ── one-shot main-turn stop/restart gate ───────────────────────────────────

/** Flags shared by the stop + restart idle gate. */
interface IdleGateOpts {
  ifIdle?: boolean;
  drain?: boolean;
}

/** Query /api/twin/workload exactly once and decide. */
async function resolveIdleGate(t: RunningInstance, opts: IdleGateOpts): Promise<GateDecision> {
  if (!opts.ifIdle) return decideGate({ ifIdle: false, probe: null, degraded: false });
  const port = t.info.port;
  if (!port) throw new Error('/api/twin/workload probe failed (no bound port); refusing to stop or restart');
  const { probe, status } = await fetchWorkload(`http://127.0.0.1:${port}`);
  if (!probe && status !== 404) {
    const reason = status > 0 ? `HTTP ${status}` : 'connection failed';
    throw new Error(`/api/twin/workload probe failed (${reason}); refusing to stop or restart`);
  }
  return decideGate({ ifIdle: true, probe, degraded: status === 404 });
}

/** Run the idle gate for one target. `--drain` is accepted but intentionally
 *  leaves local sessions untouched so boot recovery can reattach them. */
async function gateTarget(t: RunningInstance, opts: IdleGateOpts): Promise<'skip' | 'proceed'> {
  if (opts.drain) {
    // eslint-disable-next-line no-console
    console.log(`  ${t.label}: --drain is a compatibility no-op; sessions remain running for recovery.`);
  }
  const decision = await resolveIdleGate(t, opts);
  if (decision.outcome === 'skip') {
    // eslint-disable-next-line no-console
    console.log(`Skipped ${t.label} — busy: ${decision.reason} (exit 3).`);
    return 'skip';
  }
  if (decision.outcome === 'proceed-degraded') {
    // eslint-disable-next-line no-console
    console.warn(`  ${t.label}: /api/twin/workload unavailable (${decision.reason}) — proceeding without an idle check (older bundle?).`);
  } else if (opts.ifIdle) {
    // eslint-disable-next-line no-console
    console.log(`  ${t.label}: no main conversation turns in flight — proceeding.`);
  }
  return 'proceed';
}

program
  .command('stop')
  .description('Stop running Twin agent(s) started under this data root (~/.twin/data)')
  .option('-r, --data-root <dir>', 'root dir holding per-bot data dirs')
  .option('-b, --bot <id>', 'botAppId (prefix ok) of the instance to stop')
  .option('--all', 'stop every running instance under the data root')
  .option('--force', 'SIGKILL immediately instead of a graceful SIGTERM')
  .option('--if-idle', 'one-shot: skip only while a main conversation turn is in flight; exit 3 if blocked')
  .option('--drain', 'compatibility no-op; sessions remain running for restart recovery')
  .action(async (opts: { dataRoot?: string; bot?: string; all?: boolean; force?: boolean; ifIdle?: boolean; drain?: boolean }) => {
    const root = resolveDataRoot(opts.dataRoot);
    const running = await listRunning(root);
    if (running.length === 0) {
      console.log(`No running Twin instances under ${root}.`);
      return;
    }

    let targets: RunningInstance[];
    if (opts.bot) {
      targets = matchRunning(running, opts.bot);
      if (targets.length === 0) {
        console.error(`No running instance matches '${opts.bot}'. Running: ${running.map((r) => r.label).join(', ')}`);
        process.exit(1);
        return;
      }
    } else if (opts.all) {
      targets = running;
    } else if (running.length === 1) {
      targets = running;
    } else if (process.stdin.isTTY) {
      try {
        targets = await promptStop(running);
      } catch {
        console.log('Cancelled.');
        return;
      }
    } else {
      console.error(`Multiple instances running — pass --bot <id> or --all. Running: ${running.map((r) => r.label).join(', ')}`);
      process.exit(1);
      return;
    }

    if (targets.length === 0) {
      console.log('Nothing stopped.');
      return;
    }
    const results: TargetResult[] = [];
    for (const t of targets) {
      const owners = t.owners ?? [t.info];
      let blocked: 'skip' | 'error' | null = null;
      for (const owner of owners) {
        const gate = await gateTarget({ ...t, info: owner }, opts);
        if (gate !== 'proceed') {
          blocked = gate === 'skip' ? 'skip' : 'error';
          break;
        }
      }
      if (blocked) {
        results.push(blocked === 'skip' ? 'skipped' : 'error');
        continue;
      }
      for (const owner of owners) {
        await stopOne({ ...t, info: owner }, opts.force);
      }
      results.push('acted');
    }
    const code = aggregateExit(results);
    if (code !== 0) process.exit(code);
  });

/**
 * Relaunch `twin start` for one just-stopped instance, DETACHED so it survives
 * this CLI process exiting. Reuses the current node + entry script (see
 * `buildRestartLaunch`); after `twin update` re-points the shim, a `twin
 * restart` process is already the new bundle and thus boots it.
 */
function relaunchStart(dataDir: string, port: number | null | undefined, force?: boolean): number | null {
  const launch = buildRestartLaunch({ dataDir, port, force });
  const child = spawn(launch.command, launch.args, {
    detached: true,
    stdio: 'ignore',
    env: launch.env,
    windowsHide: true,
  });
  child.on('error', (err) => {
    // eslint-disable-next-line no-console
    console.error(`  relaunch failed: ${(err as Error).message}`);
  });
  child.unref();
  return child.pid ?? null;
}

/**
 * Verify an explicitly requested restart port is free before relaunching so
 * targeted restarts (such as auto-update) never silently fall back to port+1
 * or kill an unverified process.
 */
async function ensureExplicitPortFree(dataDir: string, port: number, label: string): Promise<boolean> {
  if (await waitForPortFree(port, 3000)) return true;
  const owner = await probePortOwner(port, dataDir);
  if (owner) {
    // eslint-disable-next-line no-console
    console.error(
      `  ${label}: port ${port} is still held by Twin pid ${owner.pid} for this data dir — NOT relaunching (avoids a double instance). Stop pid ${owner.pid} manually, then 'twin start --data "${dataDir}" --port ${port}'.`,
    );
  } else {
    // eslint-disable-next-line no-console
    console.error(
      `  ${label}: port ${port} is occupied by another process (not verified as this Twin bot, so it was not stopped) — NOT relaunching onto a fallback port. Free port ${port} or restart without --port.`,
    );
  }
  return false;
}

program
  .command('restart')
  .description('Restart running Twin agent(s): stop, then start the same bot (picks up a new bundle after `twin update`)')
  .option('-p, --port <number>', 'HTTP port for the restarted instance (default: reuse the current bound port)', (v) => Number.parseInt(v, 10))
  .option('-d, --data <dir>', 'explicit bot data dir (bypasses root scan; targets exactly this instance)')
  .option('-r, --data-root <dir>', 'root dir holding per-bot data dirs')
  .option('-b, --bot <id>', 'botAppId (prefix ok) of the instance to restart')
  .option('--all', 'restart every running instance under the data root')
  .option('--force', 'SIGKILL immediately instead of a graceful SIGTERM')
  .option('--if-idle', 'one-shot: skip only while a main conversation turn is in flight; exit 3 if blocked')
  .option('--drain', 'compatibility no-op; sessions remain running for restart recovery')
  .action(async (opts: { port?: number; data?: string; dataRoot?: string; bot?: string; all?: boolean; force?: boolean; ifIdle?: boolean; drain?: boolean }) => {
    const explicitPort = opts.port != null && Number.isFinite(opts.port) && opts.port > 0 ? opts.port : undefined;
    // Assemble the target list. `--data` addresses one dir directly (used by the
    // self-update chain — no root scan, no ambiguity); otherwise mirror `stop`'s
    // selection (--bot / --all / single / interactive) over the data root.
    let targets: RunningInstance[];
    let recycleDaemonRoot: string | null = null;
    if (opts.data) {
      const dataDir = resolve(opts.data);
      const owners = await getLiveOwners(dataDir, explicitPort ? [explicitPort] : []);
      if (owners.length === 0) {
        if (explicitPort !== undefined && !(await ensureExplicitPortFree(dataDir, explicitPort, basename(dataDir)))) {
          process.exit(1);
          return;
        }
        // Not currently running — nothing to stop; just start it fresh.
        const pid = relaunchStart(dataDir, explicitPort, opts.force);
        console.log(`Started ${basename(dataDir)} → pid ${pid ?? '(unknown)'}${explicitPort ? `, port ${explicitPort}` : ''}.`);
        await sleep(300);
        return;
      }
      targets = [{ dataDir, info: owners[0], owners, label: basename(dataDir) }];
    } else {
      const root = resolveDataRoot(opts.dataRoot);
      const running = await listRunning(root);
      if (running.length === 0) {
        console.log(`No running Twin instances under ${root}.`);
        return;
      }
      if (opts.bot) {
        targets = matchRunning(running, opts.bot);
        if (targets.length === 0) {
          console.error(`No running instance matches '${opts.bot}'. Running: ${running.map((r) => r.label).join(', ')}`);
          process.exit(1);
          return;
        }
      } else if (opts.all) {
        targets = running;
      } else if (running.length === 1) {
        targets = running;
      } else if (process.stdin.isTTY) {
        try {
          targets = await promptStop(running);
        } catch {
          console.log('Cancelled.');
          return;
        }
      } else {
        console.error(`Multiple instances running — pass --bot <id> or --all. Running: ${running.map((r) => r.label).join(', ')}`);
        process.exit(1);
        return;
      }
      // When restarting EVERY running bot in this dataRoot (e.g. `restart --all`
      // from `upgrade --from <zip>` or `git pull && npm run setup`), recycle the
      // dataRoot's twin-daemon between stop and relaunch so the daemon upgrades
      // to the new version in lockstep with the bots.
      if (targets.length === running.length && running.length > 0) {
        recycleDaemonRoot = root;
      }
    }

    if (targets.length === 0) {
      console.log('Nothing restarted.');
      return;
    }

    const results: TargetResult[] = [];
    if (recycleDaemonRoot) {
      // Phase 1: check idle gates across all bots first so `--if-idle` stays atomic.
      const gateStates: Array<'proceed' | 'skip' | 'error'> = [];
      for (const t of targets) {
        const owners = t.owners ?? [t.info];
        let state: 'proceed' | 'skip' | 'error' = 'proceed';
        for (const owner of owners) {
          const gate = await gateTarget({ ...t, info: owner }, opts);
          if (gate !== 'proceed') {
            state = gate === 'skip' ? 'skip' : 'error';
            break;
          }
        }
        gateStates.push(state);
      }
      if (gateStates.some((s) => s !== 'proceed')) {
        for (const s of gateStates) {
          results.push(s === 'proceed' ? 'skipped' : s === 'skip' ? 'skipped' : 'error');
        }
        const code = aggregateExit(results);
        if (code !== 0) process.exit(code);
        return;
      }

      // Phase 2: stop all bots in this dataRoot before recycling the daemon.
      // Catch per-target stop failures and guarantee Phase 4 always relaunches
      // every cleanly stopped target so a failure on bot #2 never strands bot #1 offline.
      const stoppedTargets: Array<{ target: RunningInstance; port?: number }> = [];
      let allStoppedCleanly = true;
      try {
        for (const t of targets) {
          const owners = t.owners ?? [t.info];
          const port = explicitPort ?? t.info.port ?? undefined;
          try {
            for (const owner of owners) {
              await stopOne({ ...t, info: owner }, opts.force);
            }
          } catch (err) {
            allStoppedCleanly = false;
            console.error(`  ${t.label}: stop failed (${(err as Error).message}) — skipping relaunch for this bot.`);
            results.push('error');
            continue;
          }
          const surviving = owners.filter((owner) => isPidAlive(owner.pid));
          if (surviving.length > 0) {
            allStoppedCleanly = false;
            console.error(`  ${t.label}: old pid ${surviving.map((owner) => owner.pid).join(', ')} still alive — NOT relaunching (avoids a double instance). Stop it manually, then 'twin start'.`);
            results.push('error');
            continue;
          }
          if (explicitPort !== undefined) {
            if (!(await ensureExplicitPortFree(t.dataDir, explicitPort, t.label))) {
              allStoppedCleanly = false;
              results.push('error');
              continue;
            }
          } else if (port != null) {
            await waitForPortFree(port, 3000);
          }
          stoppedTargets.push({ target: t, port });
        }

        // Phase 3: gracefully recycle twin-daemon to this CLI's version (only if all bots stopped cleanly).
        if (allStoppedCleanly && stoppedTargets.length === targets.length) {
          const { DaemonClient, ensureDaemonRunning } = await import('./daemon/client.js');
          const daemonClient = new DaemonClient(recycleDaemonRoot);
          if (await daemonClient.isAlive()) {
            await daemonClient.shutdown().catch(() => {});
            const downDeadline = Date.now() + 5_000;
            while (Date.now() < downDeadline && await daemonClient.isAlive()) {
              await sleep(100);
            }
          }
          await ensureDaemonRunning(recycleDaemonRoot).catch(() => null);
        }
      } finally {
        // Phase 4: always relaunch every cleanly stopped bot so partial failures never strand bots offline.
        for (const item of stoppedTargets) {
          const pid = relaunchStart(item.target.dataDir, item.port, opts.force);
          console.log(`  restarted ${item.target.label} → pid ${pid ?? '(unknown)'}${item.port ? `, port ${item.port}` : ''}.`);
          results.push('acted');
        }
      }
    } else {
      for (const t of targets) {
        const owners = t.owners ?? [t.info];
        const port = explicitPort ?? t.info.port ?? undefined;
        let blocked: 'skip' | 'error' | null = null;
        for (const owner of owners) {
          const gate = await gateTarget({ ...t, info: owner }, opts);
          if (gate !== 'proceed') {
            blocked = gate === 'skip' ? 'skip' : 'error';
            break;
          }
        }
        if (blocked) {
          results.push(blocked === 'skip' ? 'skipped' : 'error');
          continue;
        }
        for (const owner of owners) {
          await stopOne({ ...t, info: owner }, opts.force);
        }
        // Guard against a double-instance: only relaunch once all old pids are gone.
        const surviving = owners.filter((owner) => isPidAlive(owner.pid));
        if (surviving.length > 0) {
          console.error(`  ${t.label}: old pid ${surviving.map((owner) => owner.pid).join(', ')} still alive — NOT relaunching (avoids a double instance). Stop it manually, then 'twin start'.`);
          results.push('error');
          continue;
        }
        if (explicitPort !== undefined) {
          if (!(await ensureExplicitPortFree(t.dataDir, explicitPort, t.label))) {
            results.push('error');
            continue;
          }
        } else if (port != null) {
          await waitForPortFree(port, 3000);
        }
        const pid = relaunchStart(t.dataDir, port, opts.force);
        console.log(`  restarted ${t.label} → pid ${pid ?? '(unknown)'}${port ? `, port ${port}` : ''}.`);
        results.push('acted');
      }
    }
    // Give the detached child a beat to spawn before this process exits (Windows
    // tears down unref'd children if the parent vanishes too fast).
    await sleep(400);
    const code = aggregateExit(results);
    if (code !== 0) process.exit(code);
  });

program.addHelpText(
  'after',
  `
Examples:
  twin start                 Run the (single) configured bot
  twin start --bot 1a2b3c    Run a specific bot when several are configured
  twin start --onboard       Add a NEW bot on this machine (opens the import UI)
  twin start --all           Start every configured bot (detached; skips running ones)
  twin autostart             Start the bots whose autoStart flag is set (run at sign-in)
  twin stop                  Stop the running agent (prompts when several run)
  twin stop --all            Stop every running agent under this data root
  twin restart               Restart the running agent (stop, then start the same bot)
  twin upgrade --from <zip>  Upgrade offline from a local .zip built with npm run pack:client
  twin status                Show config, runtime lock, and a relay health probe
`,
);

// Signal handling for `start` is registered by startServer() so it can clear
// the runtime lock first. For the other (short-lived) subcommands the default
// SIGINT/SIGTERM behavior (terminate) is fine.

program.parseAsync(process.argv).catch((err) => {
  log.error('[boot] CLI failed', { err: (err as Error).message });
  process.exit(1);
});
