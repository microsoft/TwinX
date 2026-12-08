import type { Express } from 'express';
import { readFileSync } from 'node:fs';
import { log } from './shared/log.js';

export const INSTALLER_RELAY_PLACEHOLDER = '__TWIN_RELAY_URL__';
const SAFE_RELAY_ORIGIN = /^https?:\/\/[A-Za-z0-9[][A-Za-z0-9._~:/[\]-]*$/;
const AGENT_VERSION_RE = /^(0|[1-9]\d*)\.(0|[1-9]\d*)\.(0|[1-9]\d*)$/;

export function parseAgentVersion(value: unknown): string | null {
  return typeof value === 'string' && AGENT_VERSION_RE.test(value) ? value : null;
}

/** Numeric X.Y.Z semver comparison; returns null when either version is not strict X.Y.Z. */
export function compareAgentVersions(a: string, b: string): -1 | 0 | 1 | null {
  if (!AGENT_VERSION_RE.test(a) || !AGENT_VERSION_RE.test(b)) return null;
  const aa = a.split('.').map(BigInt);
  const bb = b.split('.').map(BigInt);
  for (let i = 0; i < 3; i++) {
    if (aa[i] !== bb[i]) return aa[i] > bb[i] ? 1 : -1;
  }
  return 0;
}

export type AgentVersionClassification =
  | { kind: 'unreported' }
  | { kind: 'unknown_latest'; running: string }
  | { kind: 'update_available'; running: string; stable: string }
  | { kind: 'up_to_date'; running: string; stable: string }
  | { kind: 'preview_current'; running: string; stable: string; preview: string }
  | { kind: 'preview_outdated'; running: string; stable: string; preview: string }
  | { kind: 'ahead_of_stable'; running: string; stable: string };

/**
 * Classify a bot's running version against published Stable and Preview pointers.
 * Only versions strictly older than Stable are flagged as Stable updates; versions
 * newer than Stable are treated as Preview/ahead-of-stable so Portal never prompts
 * or triggers a downgrade to an older Stable release.
 */
export function classifyAgentVersion(
  running: string | null | undefined,
  latestStable: string | null | undefined,
  latestPreview?: string | null,
): AgentVersionClassification {
  if (!running) return { kind: 'unreported' };
  const stable = parseAgentVersion(latestStable);
  if (!stable) return { kind: 'unknown_latest', running };
  const vsStable = compareAgentVersions(running, stable);
  if (vsStable === null) return { kind: 'unknown_latest', running };
  if (vsStable < 0) return { kind: 'update_available', running, stable };
  if (vsStable === 0) return { kind: 'up_to_date', running, stable };

  const preview = parseAgentVersion(latestPreview);
  if (preview) {
    const vsPreview = compareAgentVersions(running, preview);
    if (vsPreview === 0) return { kind: 'preview_current', running, stable, preview };
    if (vsPreview !== null && vsPreview < 0) return { kind: 'preview_outdated', running, stable, preview };
  }
  return { kind: 'ahead_of_stable', running, stable };
}

/** Bind the deployment's own public base URL into a served installer script. */
export function renderInstallScript(content: string, publicBaseUrl: string): string {
  const trimmed = publicBaseUrl.trim().replace(/\/+$/, '');
  let parsed: URL;
  try {
    parsed = new URL(trimmed);
  } catch {
    throw new Error(`Invalid relay publicBaseUrl for installer script: ${publicBaseUrl}`);
  }
  if (
    (parsed.protocol !== 'http:' && parsed.protocol !== 'https:')
    || parsed.username || parsed.password || parsed.search || parsed.hash
    || !SAFE_RELAY_ORIGIN.test(trimmed)
  ) {
    throw new Error(`Invalid relay publicBaseUrl for installer script: ${publicBaseUrl}`);
  }
  return content.replaceAll(INSTALLER_RELAY_PLACEHOLDER, trimmed);
}

/** Keep shared metadata, installers and bundle downloads on the same public source. */
export function mountAgentVersions(
  app: Express, resolveFile: (name: string) => string | null, sourceUrl?: string,
): void {
  if (sourceUrl) {
    log.info('Using shared agent distribution', { sourceUrl });
    for (const path of ['/api/agent/versions', '/install.ps1', '/install.sh', '/uninstall.ps1', '/install-voice-devagent.ps1']) {
      app.get(path, (_req, res) => {
        res.set('Cache-Control', 'no-store').redirect(307, `${sourceUrl}${path}`);
      });
    }
    app.get<{ name: string }>('/agent/:name', (req, res) => {
      res.set('Cache-Control', 'no-store').redirect(307, `${sourceUrl}/agent/${encodeURIComponent(req.params.name)}`);
    });
    return;
  }
  app.get('/api/agent/versions', (_req, res) => {
    const errors: Partial<Record<'stable' | 'preview', string>> = {};
    const read = (channel: 'stable' | 'preview', name: string): Record<string, unknown> | null => {
      try {
        const file = resolveFile(name);
        if (!file) return null;
        const value: unknown = JSON.parse(readFileSync(file, 'utf8'));
        if (!value || typeof value !== 'object' || !('version' in value) || typeof value.version !== 'string'
          || !/^\d+\.\d+\.\d+$/.test(value.version) || !('bundle' in value)
          || value.bundle !== `twin-main-${value.version}.zip`) throw new Error('Invalid published version metadata');
        let integrity: object | null = null;
        if (!('sha256' in value)) {
          const sidecar = resolveFile(`twin-main-${value.version}.json`);
          if (sidecar) {
            const details: unknown = JSON.parse(readFileSync(sidecar, 'utf8'));
            if (!details || typeof details !== 'object' || !('version' in details) || details.version !== value.version
              || !('bundle' in details) || details.bundle !== value.bundle) throw new Error('Version integrity sidecar mismatch');
            integrity = details;
          }
        }
        const metadata: Record<string, unknown> = { version: value.version, bundle: value.bundle };
        for (const key of ['sha256', 'size', 'platform', 'nodeVersion', 'nodeAbi']) {
          if (key in value) metadata[key] = Reflect.get(value, key);
          else if (integrity && key in integrity) metadata[key] = Reflect.get(integrity, key);
        }
        return metadata;
      } catch (error) {
        errors[channel] = (error as Error).message;
        log.warn('Distribution version metadata unavailable', { channel, error: errors[channel] });
        return null;
      }
    };
    res.set('Cache-Control', 'no-store').json({
      stable: read('stable', 'version.json'),
      preview: read('preview', 'prerelease.json'),
      errors,
    });
  });
}
