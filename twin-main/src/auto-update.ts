// Copyright (c) Microsoft Corporation.
// Licensed under the MIT License.

import { z } from 'zod';
import { getLogger } from './log.js';

const log = getLogger('auto-update');
const versionPattern = /^(0|[1-9]\d*)\.(0|[1-9]\d*)\.(0|[1-9]\d*)$/;
const SHARED_BUNDLE_PLATFORM = 'win32-x64';
const SHARED_BUNDLE_HOSTS = new Set([
  'win32-x64', 'win32-arm64',
  'linux-x64', 'linux-arm64',
  'darwin-x64', 'darwin-arm64',
]);
const Metadata = z.object({
  version: z.string().regex(versionPattern),
  bundle: z.string(),
  sha256: z.string().regex(/^[a-f0-9]{64}$/),
  size: z.number().int().positive().max(1_000_000_000),
  platform: z.string(),
}).refine(value => value.bundle === `twin-main-${value.version}.zip`, 'Bundle name must match version');
export type UpdateMetadata = z.infer<typeof Metadata>;
export type UpdatePhase = 'disabled' | 'checking' | 'detected' | 'waiting-idle' | 'waiting-install' | 'downloading' | 'verifying' | 'installing' | 'preparing' | 'installed' | 'restarting' | 'current' | 'skipped' | 'error';
export interface UpdateEvent { at: number; phase: UpdatePhase; version: string | null; reason: string }

/** Exact host matches are always compatible; the shared win32-x64 bundle is also
 *  supported on Windows, Linux, and macOS x64/arm64 hosts where the installer
 *  prepares native dependencies for the host platform. */
export function isCompatiblePlatform(
  bundlePlatform: string,
  hostPlatform: string = process.platform,
  hostArch: string = process.arch,
): boolean {
  const host = `${hostPlatform}-${hostArch}`;
  if (bundlePlatform === host) return true;
  return bundlePlatform === SHARED_BUNDLE_PLATFORM && SHARED_BUNDLE_HOSTS.has(host);
}

export function newerVersion(candidate: string, running: string): boolean {
  if (!versionPattern.test(candidate) || !versionPattern.test(running)) throw new Error('Invalid update version');
  const aa = candidate.split('.').map(BigInt);
  const bb = running.split('.').map(BigInt);
  for (let i = 0; i < 3; i++) if (aa[i] !== bb[i]) return aa[i] > bb[i];
  return false;
}

export interface UpdateVersions {
  stable: unknown | null;
  preview: unknown | null;
  errors: Partial<Record<'stable' | 'preview', string>>;
}
const versionCache = new Map<string, { at: number; versions: UpdateVersions }>();
export async function fetchUpdateVersions(relayUrl: string, useCache = false): Promise<UpdateVersions> {
  const base = relayUrl.replace(/^wss:/i, 'https:').replace(/^ws:/i, 'http:').replace(/\/+$/, '');
  const url = new URL(base);
  if (url.protocol !== 'https:' && !(url.protocol === 'http:' && ['localhost', '127.0.0.1', '[::1]'].includes(url.hostname))) {
    throw new Error('Automatic updates require HTTPS');
  }
  const cached = versionCache.get(base);
  if (useCache && cached && Date.now() - cached.at < 60_000) return cached.versions;
  const response = await fetch(`${base}/api/agent/versions`, { signal: AbortSignal.timeout(5000), cache: 'no-store' });
  let versions: UpdateVersions;
  if (response.status === 404) {
    const results = await Promise.allSettled(['version.json', 'prerelease.json'].map(async name => {
    const response = await fetch(`${base}/agent/${name}`, { signal: AbortSignal.timeout(5000), cache: 'no-store' });
    if (response.status === 404 && name === 'prerelease.json') return null; // old Relay
    if (!response.ok) throw new Error(`Update metadata ${name}: HTTP ${response.status}`);
    return response.json() as Promise<unknown>;
    }));
    versions = { stable: null, preview: null, errors: {} };
    for (const [i, result] of results.entries()) {
      const channel = i === 0 ? 'stable' : 'preview';
      if (result.status === 'fulfilled') versions[channel] = result.value;
      else versions.errors[channel] = (result.reason as Error).message;
    }
  } else {
    if (!response.ok) throw new Error(`Version catalog: HTTP ${response.status}`);
    const catalog = z.object({
      stable: z.unknown().nullable(), preview: z.unknown().nullable(),
      errors: z.object({ stable: z.string().optional(), preview: z.string().optional() }).default({}),
    }).refine(value => Object.hasOwn(value, 'stable') && Object.hasOwn(value, 'preview'), 'Catalog must include both channels')
      .parse(await response.json());
    versions = { stable: catalog.stable, preview: catalog.preview, errors: catalog.errors };
  }
  versionCache.set(base, { at: Date.now(), versions });
  return versions;
}

export async function fetchUpdateCandidate(relayUrl: string, running: string, channel: 'stable' | 'preview' = 'stable',
  onSkip?: (version: string | null, reason: string) => void,
  host: { platform: string; arch: string } = { platform: process.platform, arch: process.arch }): Promise<UpdateMetadata | null> {
  const versions = await fetchUpdateVersions(relayUrl);
  if (versions.errors[channel]) throw new Error(versions.errors[channel]);
  const body = versions[channel];
  if (body === null || body === undefined) return null;
  const version = z.object({ version: z.string().regex(versionPattern) }).parse(body).version;
  if (!newerVersion(version, running)) {
    onSkip?.(version, `No newer version in ${channel}`);
    return null;
  }
  const candidate = Metadata.parse(body);
  if (!isCompatiblePlatform(candidate.platform, host.platform, host.arch)) {
    log.warn('update skipped for incompatible platform', {
      version: candidate.version, platform: candidate.platform, hostPlatform: `${host.platform}-${host.arch}`,
    });
    onSkip?.(candidate.version, `Incompatible platform: ${candidate.platform}`);
    return null;
  }
  return candidate;
}

export interface AutoUpdateDependencies {
  running: string;
  enabled: () => Promise<boolean>;
  candidate: () => Promise<UpdateMetadata | null>;
  idle: () => boolean;
  idleReason?: () => string;
  allowed?: (candidate: UpdateMetadata) => Promise<boolean>;
  install: (candidate: UpdateMetadata, progress: (phase: UpdatePhase, reason: string) => void) => Promise<void>;
  restart: (candidate: UpdateMetadata) => boolean | Promise<boolean>;
  onEvent?: (event: UpdateEvent) => void;
}

/** One short readiness check; metadata is polled at most every five minutes.
 *  Verified packages are pre-downloaded and staged even while busy so brief
 *  idle windows are not spent installing; restarts still wait for idle. */
export class AutoUpdater {
  readonly status: {
    enabled: boolean; phase: UpdatePhase; candidate: string | null; error: string | null;
    reason: string; since: number; checkedAt: number | null; nextCheckAt: number | null; waitingSince: number | null;
  } = { enabled: false, phase: 'disabled', candidate: null, error: null, reason: 'Automatic updates are off',
    since: Date.now(), checkedAt: null, nextCheckAt: null, waitingSince: null };
  private candidate: UpdateMetadata | null = null;
  private installed = false;
  private nextCheck = 0;
  private polling = false;
  private stopped = false;
  private timer?: NodeJS.Timeout;
  private recordedState = false;
  constructor(private readonly deps: AutoUpdateDependencies) {}

  record(phase: UpdatePhase, reason: string, version = this.status.candidate): void {
    const event = { at: Date.now(), phase, version, reason };
    log.info('update lifecycle', event);
    this.deps.onEvent?.(event);
  }
  private transition(phase: UpdatePhase, reason: string): void {
    if (!this.recordedState || this.status.phase !== phase || this.status.reason !== reason) {
      this.record(phase, reason);
      this.recordedState = true;
      this.status.since = Date.now();
    }
    this.status.phase = phase;
    this.status.reason = reason;
    if (phase === 'waiting-idle') this.status.waitingSince ??= Date.now();
    else if (['disabled', 'current', 'restarting', 'error'].includes(phase)) this.status.waitingSince = null;
  }
  start(): void {
    if (this.timer) clearInterval(this.timer);
    this.stopped = false;
    this.timer = setInterval(() => { void this.poll(); }, 15_000);
    this.timer.unref();
    void this.poll();
  }
  stop(): void { this.stopped = true; if (this.timer) clearInterval(this.timer); this.timer = undefined; }
  refresh(): void { this.nextCheck = 0; void this.poll(); }

  private async stillAllowed(): Promise<boolean> {
    if (!this.candidate || !this.deps.allowed || await this.deps.allowed(this.candidate)) return true;
    this.record('skipped', 'Candidate excluded by the current update channel');
    this.candidate = null;
    this.status.candidate = null;
    this.installed = false;
    this.nextCheck = 0;
    this.transition('current', 'Selected update channel excludes the previous candidate');
    return false;
  }

  async poll(now = Date.now()): Promise<void> {
    if (this.stopped || this.polling || this.status.phase === 'restarting') return;
    this.polling = true;
    try {
      this.status.enabled = await this.deps.enabled();
      if (!this.status.enabled) { this.transition('disabled', 'Automatic updates are off'); return; }
      if (now >= this.nextCheck) {
        this.nextCheck = now + 300_000;
        this.status.nextCheckAt = this.nextCheck;
        this.status.checkedAt = Date.now();
        this.transition('checking', 'Checking published version metadata');
        const candidate = await this.deps.candidate();
        this.status.checkedAt = Date.now();
        if (candidate?.version !== this.candidate?.version || candidate?.sha256 !== this.candidate?.sha256) {
          this.candidate = candidate;
          this.installed = false;
          this.status.waitingSince = null;
        }
        this.status.candidate = this.candidate?.version ?? null;
        this.status.error = null;
        if (candidate) this.transition('detected', `New version detected: ${candidate.version}`);
      }
      if (!this.candidate) { this.transition(this.status.error ? 'error' : 'current', this.status.error ?? 'No newer compatible version'); return; }
      if (this.stopped) return;
      if (!this.installed) {
        if (!await this.stillAllowed()) return;
        this.transition('preparing', 'Starting verified installer');
        await this.deps.install(this.candidate, (phase, reason) => this.transition(phase, reason));
        this.installed = true;
        this.transition('installed', 'Verified package installed; waiting for idle before restart');
        log.info('candidate installed', { version: this.candidate.version });
        // The toggle can change during installation.
        this.status.enabled = await this.deps.enabled();
        if (this.stopped || !this.status.enabled) { this.transition('disabled', 'Update restart skipped because automatic updates were disabled'); return; }
      }
      this.transition('waiting-idle', this.deps.idleReason?.() ?? 'Waiting for no active work and 30 seconds quiet');
      if (this.stopped || !this.deps.idle()) return;
      if (!await this.stillAllowed()) return;
      if (this.deps.idle() && await this.deps.restart(this.candidate)) this.transition('restarting', 'Restarting this bot on the verified version');
    } catch (error) {
      this.status.error = (error as Error).message;
      this.transition('error', this.status.error);
      this.nextCheck = now + 300_000;
      this.status.nextCheckAt = this.nextCheck;
      this.candidate = null;
      this.status.candidate = null;
      this.installed = false;
      log.error('automatic update failed', { error: this.status.error });
    } finally { this.polling = false; }
  }
}
