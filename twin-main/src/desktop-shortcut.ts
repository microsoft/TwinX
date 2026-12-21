// Copyright (c) Microsoft Corporation.
// Licensed under the MIT License.

// Windows desktop / Start Menu / Startup shortcuts for an onboarded bot.
//
// Clicking a shortcut runs `twin start --bot <id>`, which starts the bot when
// it is not running and otherwise just opens the already-running instance's
// console (see the lock handling in index.ts).
//
// Shortcuts are created at onboard time or on demand from Settings. Existing
// installs upgrade through the same on-demand path, so there is no migration
// step: Settings reports whether the shortcut is present and offers to create it.

import { promises as fs, existsSync, mkdirSync, writeFileSync } from 'node:fs';
import { spawn } from 'node:child_process';
import { homedir, tmpdir } from 'node:os';
import { join, resolve } from 'node:path';
import { getLogger } from './log.js';

const log = getLogger('shortcut');

export interface ShortcutTarget {
  botAppId: string;
  displayName: string;
  /** `<dataDir>/bot-icon.png`, when the bundle carried an icon. */
  iconPngPath?: string | null;
}

export interface ShortcutStatus {
  supported: boolean;
  desktop: boolean;
  startMenu: boolean;
  startup: boolean;
}

export function isWindows(): boolean {
  return process.platform === 'win32';
}

function sanitize(name: string): string {
  const cleaned = name.replace(/[\\/:*?"<>|]/g, ' ').replace(/\s+/g, ' ').trim();
  return cleaned.slice(0, 60) || 'Twin';
}

function desktopDir(): string {
  return process.env.USERPROFILE ? join(process.env.USERPROFILE, 'Desktop') : join(homedir(), 'Desktop');
}

function startMenuDir(): string {
  const appData = process.env.APPDATA ?? join(homedir(), 'AppData', 'Roaming');
  return join(appData, 'Microsoft', 'Windows', 'Start Menu', 'Programs');
}

function startupDir(): string {
  const appData = process.env.APPDATA ?? join(homedir(), 'AppData', 'Roaming');
  return join(appData, 'Microsoft', 'Windows', 'Start Menu', 'Programs', 'Startup');
}

export function shortcutPaths(target: Pick<ShortcutTarget, 'displayName'>): {
  desktop: string;
  startMenu: string;
  startup: string;
} {
  const file = `${sanitize(target.displayName)}.lnk`;
  return {
    desktop: join(desktopDir(), file),
    startMenu: join(startMenuDir(), file),
    startup: join(startupDir(), 'Twin Auto Start.lnk'),
  };
}

function twinHome(): string {
  return join(homedir(), '.twin');
}

/** Write the launcher that shortcuts point at, and return its path.
 *
 *  A .lnk targeting a .cmd always flashes a console window — `WindowStyle = 7`
 *  only minimizes it, so the user still gets an empty black-then-white window
 *  sitting in the taskbar for as long as the command runs. Going through
 *  `wscript` + a .vbs that launches with intWindowStyle 0 is the standard way
 *  to get no window at all. The .vbs is regenerated on every shortcut create,
 *  so it tracks the current install. */
function writeLauncherVbs(): string {
  const dir = join(twinHome(), 'bin');
  const vbs = join(dir, 'twin-launch.vbs');
  const shim = join(dir, 'twin.cmd');
  // WshShell.Run(cmd, 0, False): 0 = hidden window, False = don't wait.
  const body = [
    'Dim args, i, cmd',
    'Set sh = CreateObject("WScript.Shell")',
    'cmd = ""',
    'For i = 0 To WScript.Arguments.Count - 1',
    '  cmd = cmd & " " & """" & WScript.Arguments(i) & """"',
    'Next',
    `sh.Run """${shim}""" & cmd, 0, False`,
  ].join('\r\n');
  mkdirSync(dir, { recursive: true });
  writeFileSync(vbs, body, 'latin1');
  return vbs;
}

/** Prefer the installed `twin` shim; fall back to this checkout's entry point
 *  so a dev install still produces a working shortcut. A null botAppId builds
 *  the sign-in launcher instead of a single-bot one.
 *
 *  The bot launcher addresses its data dir explicitly. The shim pins
 *  TWIN_DATA_ROOT to `~/.twin/data`, so a bot living anywhere else — a dev
 *  checkout, a second root — would otherwise not be found and the shortcut
 *  would fail silently. */
function resolveLauncher(botAppId: string | null, dataDir?: string): { target: string; args: string } {
  const shim = join(twinHome(), 'bin', 'twin.cmd');
  if (existsSync(shim)) {
    // Quote the data dir so wscript keeps it as one argument; the .vbs
    // re-quotes each argument when it builds the command line.
    const args = botAppId && dataDir ? `start --data "${dataDir}"` : 'autostart';
    return { target: 'wscript.exe', args: `"${writeLauncherVbs()}" ${args}` };
  }
  const command = botAppId && dataDir ? `start --data "${dataDir}"` : 'autostart';
  const entry = resolve(process.argv[1] ?? '');
  return { target: process.execPath, args: `"${entry}" ${command}` };
}

/** Wrap a PNG in an ICO container.
 *
 *  Windows accepts a PNG-compressed icon image directly, so this is a 22-byte
 *  header in front of the original bytes — no image library, no re-encoding. */
export function pngToIco(png: Buffer): Buffer {
  const pngSignature = Buffer.from([0x89, 0x50, 0x4e, 0x47, 0x0d, 0x0a, 0x1a, 0x0a]);
  if (png.length < 24 || !png.subarray(0, 8).equals(pngSignature)) {
    throw new Error('not a PNG');
  }
  const width = png.readUInt32BE(16);
  const height = png.readUInt32BE(20);
  const header = Buffer.alloc(6);
  header.writeUInt16LE(0, 0);
  header.writeUInt16LE(1, 2); // 1 = icon
  header.writeUInt16LE(1, 4); // one image
  const entry = Buffer.alloc(16);
  entry.writeUInt8(width >= 256 ? 0 : width, 0); // 0 means 256
  entry.writeUInt8(height >= 256 ? 0 : height, 1);
  entry.writeUInt8(0, 2); // palette
  entry.writeUInt8(0, 3); // reserved
  entry.writeUInt16LE(1, 4); // colour planes
  entry.writeUInt16LE(32, 6); // bits per pixel
  entry.writeUInt32LE(png.length, 8);
  entry.writeUInt32LE(header.length + entry.length, 12);
  return Buffer.concat([header, entry, png]);
}

async function writeIcon(target: ShortcutTarget, dataDir: string): Promise<string | null> {
  if (!target.iconPngPath) return null;
  try {
    const png = await fs.readFile(target.iconPngPath);
    const ico = pngToIco(png);
    const icoPath = join(dataDir, 'bot-icon.ico');
    await fs.writeFile(icoPath, ico);
    return icoPath;
  } catch (err) {
    log.warn('icon conversion failed — shortcut will use the default icon', {
      err: (err as Error).message,
    });
    return null;
  }
}

function runPowerShell(script: string): Promise<void> {
  return new Promise((resolvePromise, reject) => {
    const file = join(tmpdir(), `twin-shortcut-${process.pid}-${Date.now()}.ps1`);
    fs.writeFile(file, script, 'utf8')
      .then(() => {
        const child = spawn(
          'powershell.exe',
          ['-NoProfile', '-NonInteractive', '-ExecutionPolicy', 'Bypass', '-File', file],
          { windowsHide: true, stdio: ['ignore', 'ignore', 'pipe'] },
        );
        let stderr = '';
        child.stderr?.on('data', (c) => { stderr += String(c); });
        child.on('error', (err) => { void fs.unlink(file).catch(() => {}); reject(err); });
        child.on('close', (code) => {
          void fs.unlink(file).catch(() => {});
          if (code === 0) resolvePromise();
          else reject(new Error(`powershell exited ${code}${stderr ? `: ${stderr.slice(0, 300)}` : ''}`));
        });
      })
      .catch(reject);
  });
}

function psQuote(s: string): string {
  return `'${s.replace(/'/g, "''")}'`;
}

function createLnkScript(
  lnkPath: string,
  target: string,
  args: string,
  description: string,
  iconPath: string | null,
): string {
  return [
    `$dir = Split-Path -Parent ${psQuote(lnkPath)}`,
    `if (-not (Test-Path $dir)) { New-Item -ItemType Directory -Path $dir -Force | Out-Null }`,
    `$s = (New-Object -ComObject WScript.Shell).CreateShortcut(${psQuote(lnkPath)})`,
    `$s.TargetPath = ${psQuote(target)}`,
    `$s.Arguments = ${psQuote(args)}`,
    `$s.WorkingDirectory = ${psQuote(twinHome())}`,
    `$s.Description = ${psQuote(description)}`,
    // 1 = normal. The launcher itself hides the window, so minimizing here
    // would only leave a stray taskbar entry.
    `$s.WindowStyle = 1`,
    iconPath ? `$s.IconLocation = ${psQuote(iconPath)}` : '',
    `$s.Save()`,
  ].filter(Boolean).join('\n');
}

/** Create the desktop + Start Menu shortcuts for one bot, plus the single
 *  Startup entry.
 *
 *  The Startup entry just runs `twin autostart`, which launches only the bots
 *  whose own `autoStart` flag is set. It is therefore harmless when nothing is
 *  enabled, and installing it once here means the toggle is a pure config
 *  change rather than something that installs and uninstalls shortcuts. */
export async function createBotShortcuts(
  target: ShortcutTarget,
  dataDir: string,
): Promise<{ created: string[]; skipped: string | null }> {
  if (!isWindows()) return { created: [], skipped: 'shortcuts are only supported on Windows' };
  const icon = await writeIcon(target, dataDir);
  const paths = shortcutPaths(target);
  const launcher = resolveLauncher(target.botAppId, dataDir);
  const autoStart = resolveLauncher(null);
  const description = `Start ${target.displayName} (Twin)`;
  const script = [
    createLnkScript(paths.desktop, launcher.target, launcher.args, description, icon),
    createLnkScript(paths.startMenu, launcher.target, launcher.args, description, icon),
    createLnkScript(paths.startup, autoStart.target, autoStart.args, 'Start Twin bots at sign-in', null),
  ].join('\n');
  await runPowerShell(script);
  log.info('shortcuts created', { bot: target.botAppId.slice(0, 8), desktop: paths.desktop });
  return { created: [paths.desktop, paths.startMenu, paths.startup], skipped: null };
}

export function shortcutStatus(target: Pick<ShortcutTarget, 'displayName'>): ShortcutStatus {
  if (!isWindows()) return { supported: false, desktop: false, startMenu: false, startup: false };
  const paths = shortcutPaths(target);
  return {
    supported: true,
    desktop: existsSync(paths.desktop),
    startMenu: existsSync(paths.startMenu),
    startup: existsSync(paths.startup),
  };
}

/**
 * Refresh existing desktop / Start Menu shortcuts after a bot display-name or
 * icon change. Never creates shortcuts if the user does not already have one.
 */
export async function syncBotShortcutsIfPresent(
  prevDisplayName: string,
  target: ShortcutTarget,
  dataDir: string,
): Promise<{ updated: boolean; removed: string[] }> {
  if (!isWindows()) return { updated: false, removed: [] };
  const prev = shortcutPaths({ displayName: prevDisplayName });
  const next = shortcutPaths(target);
  const hadPrevDesktop = existsSync(prev.desktop);
  const hadPrevStartMenu = existsSync(prev.startMenu);
  const hadNextDesktop = existsSync(next.desktop);
  const hadNextStartMenu = existsSync(next.startMenu);
  if (!hadPrevDesktop && !hadPrevStartMenu && !hadNextDesktop && !hadNextStartMenu) {
    return { updated: false, removed: [] };
  }
  await createBotShortcuts(target, dataDir);
  const removed: string[] = [];
  // Windows NTFS paths are case-insensitive; never unlink when only casing changed.
  if (hadPrevDesktop && prev.desktop.toLowerCase() !== next.desktop.toLowerCase()) {
    await fs.unlink(prev.desktop).then(() => removed.push(prev.desktop)).catch(() => {});
  }
  if (hadPrevStartMenu && prev.startMenu.toLowerCase() !== next.startMenu.toLowerCase()) {
    await fs.unlink(prev.startMenu).then(() => removed.push(prev.startMenu)).catch(() => {});
  }
  return { updated: true, removed };
}

/** Used by uninstall to avoid leaving dead shortcuts behind. */
export async function removeBotShortcuts(displayName: string): Promise<void> {
  if (!isWindows()) return;
  const paths = shortcutPaths({ displayName });
  for (const p of [paths.desktop, paths.startMenu]) {
    await fs.unlink(p).catch(() => {});
  }
}
