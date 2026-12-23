// Copyright (c) Microsoft Corporation.
// Licensed under the MIT License.

// Persisted Copilot CLI authentication health tracking for deduplicated
// private Owner 1:1 alerting on unexpected sign-out.

import { randomUUID } from 'node:crypto';
import { existsSync, readFileSync, renameSync, unlinkSync, writeFileSync } from 'node:fs';
import { join } from 'node:path';
import type { ConversationRow } from './repo/conversations.js';
import type { MessageOutput, MessageOutputResult } from './message-output.js';
import { getLogger } from './log.js';

const log = getLogger('copilot-auth-health');

export const COPILOT_AUTH_STATE_FILE = 'copilot-auth-state.json';

export type CopilotAuthProbeStatus =
  | 'authenticated'
  | 'unauthenticated'
  | 'unknown'
  | 'not-applicable';

export type OwnerAuthAlertReason = 'boot-auth-loss' | 'runtime-auth-loss';

export interface CopilotAuthLossRecord {
  episodeId: string;
  detectedAt: number;
  statusMessage?: string | null;
}

export interface OwnerAuthAlertRecord {
  at: number;
  reason: OwnerAuthAlertReason;
  episodeId?: string;
}

export interface CopilotAuthState {
  authenticatedBaseline?: boolean;
  lastAuthenticatedAt?: number;
  authLoss?: CopilotAuthLossRecord | null;
  ownerAlertSent?: OwnerAuthAlertRecord | null;
}

export interface CopilotAuthProbeInput {
  status: CopilotAuthProbeStatus;
  statusMessage?: string | null;
}

export interface CopilotAuthEvaluation {
  status: CopilotAuthProbeStatus;
  authLoss: CopilotAuthLossRecord | null;
  isNewAuthLoss: boolean;
  recovered: boolean;
}

function writeJsonAtomic(filePath: string, value: unknown): void {
  const temp = `${filePath}.${process.pid}.${Date.now()}.tmp`;
  try {
    writeFileSync(temp, `${JSON.stringify(value, null, 2)}\n`, 'utf8');
    renameSync(temp, filePath);
  } finally {
    if (existsSync(temp)) {
      try { unlinkSync(temp); } catch { /* best-effort */ }
    }
  }
}

function parseAuthLoss(raw: unknown): CopilotAuthLossRecord | null {
  if (!raw || typeof raw !== 'object') return null;
  const r = raw as Record<string, unknown>;
  if (typeof r.detectedAt !== 'number' || !Number.isFinite(r.detectedAt)) return null;
  const episodeId = typeof r.episodeId === 'string' && r.episodeId.trim()
    ? r.episodeId.trim()
    : `legacy-${r.detectedAt}`;
  return {
    episodeId,
    detectedAt: r.detectedAt,
    statusMessage: typeof r.statusMessage === 'string' && r.statusMessage.trim()
      ? r.statusMessage.trim()
      : null,
  };
}

function parseAlertRecord(raw: unknown): OwnerAuthAlertRecord | null {
  if (!raw || typeof raw !== 'object') return null;
  const r = raw as Record<string, unknown>;
  if (typeof r.at !== 'number' || !Number.isFinite(r.at)) return null;
  const reason: OwnerAuthAlertReason = r.reason === 'boot-auth-loss' || r.reason === 'runtime-auth-loss'
    ? r.reason
    : 'runtime-auth-loss';
  const episodeId = typeof r.episodeId === 'string' && r.episodeId.trim() ? r.episodeId.trim() : undefined;
  return { at: r.at, reason, ...(episodeId ? { episodeId } : {}) };
}

export function readCopilotAuthState(dataDir: string): CopilotAuthState {
  const filePath = join(dataDir, COPILOT_AUTH_STATE_FILE);
  if (!existsSync(filePath)) return {};
  try {
    const raw = JSON.parse(readFileSync(filePath, 'utf8')) as Record<string, unknown>;
    if (!raw || typeof raw !== 'object') return {};
    return {
      ...(raw.authenticatedBaseline === true ? { authenticatedBaseline: true } : {}),
      ...(typeof raw.lastAuthenticatedAt === 'number' && Number.isFinite(raw.lastAuthenticatedAt)
        ? { lastAuthenticatedAt: raw.lastAuthenticatedAt } : {}),
      authLoss: parseAuthLoss(raw.authLoss),
      ownerAlertSent: parseAlertRecord(raw.ownerAlertSent),
    };
  } catch (err) {
    log.warn('copilot auth state file unreadable; ignoring', {
      filePath,
      err: err instanceof Error ? err.message : String(err),
    });
    return {};
  }
}

export function writeCopilotAuthState(dataDir: string, state: CopilotAuthState): void {
  try {
    writeJsonAtomic(join(dataDir, COPILOT_AUTH_STATE_FILE), state);
  } catch (err) {
    log.warn('failed to persist copilot auth state', {
      dataDir,
      err: err instanceof Error ? err.message : String(err),
    });
  }
}

export function recordCopilotAuthenticated(
  dataDir: string,
  now = Date.now(),
): { recovered: boolean } {
  const prev = readCopilotAuthState(dataDir);
  const recovered = Boolean(prev.authLoss || prev.ownerAlertSent);
  const needsWrite = prev.authenticatedBaseline !== true
    || prev.authLoss != null
    || prev.ownerAlertSent != null
    || typeof prev.lastAuthenticatedAt !== 'number';
  if (needsWrite) {
    writeCopilotAuthState(dataDir, {
      authenticatedBaseline: true,
      lastAuthenticatedAt: now,
      authLoss: null,
      ownerAlertSent: null,
    });
  }
  return { recovered };
}

/** Clear the authenticated baseline after an explicit Owner `/login logout`
 *  so intentional sign-out never triggers unsolicited auth-loss alerts. */
export function recordCopilotExplicitLogout(dataDir: string): void {
  writeCopilotAuthState(dataDir, {
    authenticatedBaseline: false,
    authLoss: null,
    ownerAlertSent: null,
  });
}

/**
 * Evaluate a Copilot CLI auth probe against the persisted baseline:
 * - `not-applicable` and `unknown` (timeout / transient RPC or network error)
 *   never record auth loss or clear the prior authenticated baseline.
 * - `authenticated` establishes the baseline and resets prior auth-loss / alert dedupe.
 * - `unauthenticated` records auth loss ONLY when this bot was previously authenticated
 *   (excluding fresh signed-out installs and explicit Owner `/login logout`).
 */
export function evaluateCopilotAuthProbe(
  dataDir: string,
  probe: CopilotAuthProbeInput,
  now = Date.now(),
): CopilotAuthEvaluation {
  if (probe.status === 'not-applicable' || probe.status === 'unknown') {
    return {
      status: probe.status,
      authLoss: null,
      isNewAuthLoss: false,
      recovered: false,
    };
  }

  if (probe.status === 'authenticated') {
    const { recovered } = recordCopilotAuthenticated(dataDir, now);
    return {
      status: 'authenticated',
      authLoss: null,
      isNewAuthLoss: false,
      recovered,
    };
  }

  const prev = readCopilotAuthState(dataDir);
  const statusMessage = probe.statusMessage?.trim() || null;

  if (prev.authLoss) {
    return {
      status: 'unauthenticated',
      authLoss: prev.authLoss,
      isNewAuthLoss: false,
      recovered: false,
    };
  }

  if (prev.authenticatedBaseline === true) {
    const authLoss: CopilotAuthLossRecord = {
      episodeId: randomUUID(),
      detectedAt: now,
      statusMessage,
    };
    writeCopilotAuthState(dataDir, {
      ...prev,
      authLoss,
    });
    return {
      status: 'unauthenticated',
      authLoss,
      isNewAuthLoss: true,
      recovered: false,
    };
  }

  return {
    status: 'unauthenticated',
    authLoss: null,
    isNewAuthLoss: false,
    recovered: false,
  };
}

export function readCopilotAuthLoss(dataDir: string): CopilotAuthLossRecord | null {
  return readCopilotAuthState(dataDir).authLoss ?? null;
}

export function formatOwnerAuthAlertMessage(opts: {
  detail?: string | null;
}): string {
  const cleanDetail = opts.detail?.trim() || null;
  const detailLine = cleanDetail ? ` (${cleanDetail})` : '';
  return [
    '**Copilot authentication required**',
    `Copilot CLI is no longer signed in${detailLine}, so replies are currently failing. Other conversations are receiving a neutral unavailable notice instead of sign-in instructions.`,
    'Send `/login` here to sign in or switch accounts, or run `node dist/index.js login` from `twin-main/` on this machine (then select **Restart Copilot** in Twin Console if needed).',
  ].join('\n\n');
}

export type CopilotAuthDataDir = string | (() => string | null | undefined);

function resolveAuthDataDir(dataDir: CopilotAuthDataDir): string | null {
  const raw = typeof dataDir === 'function' ? dataDir() : dataDir;
  if (typeof raw !== 'string') return null;
  const trimmed = raw.trim();
  return trimmed ? trimmed : null;
}

export interface OwnerAuthAlertCoordinatorDeps {
  dataDir: CopilotAuthDataDir;
  resolveOwnerPersonal: () => ConversationRow | undefined;
  getRelay: () => MessageOutput | null;
  isRelayConnected: () => boolean;
  lastUserActor?: (conversationId: string) => { id: string; name?: string | null } | null | undefined;
  now?: () => number;
}

export type OwnerAuthAlertOutcome =
  | { status: 'sent'; messageId: string }
  | { status: 'already_sent' }
  | { status: 'in_flight' }
  | { status: 'not_configured' }
  | { status: 'relay_unavailable' }
  | { status: 'owner_personal_unavailable' }
  | { status: 'delivery_uncertain'; error: string }
  | { status: 'send_failed'; error: string };

/** Sends at most ONE private Owner 1:1 alert per auth-loss episode (persisted
 *  across restarts until Copilot authentication recovers). */
export class OwnerAuthAlertCoordinator {
  private readonly inFlightEpisodes = new Set<string>();

  constructor(private readonly deps: OwnerAuthAlertCoordinatorDeps) {}

  async notifyOnce(opts: {
    reason: OwnerAuthAlertReason;
    detail?: string | null;
    episodeId?: string;
  }): Promise<OwnerAuthAlertOutcome> {
    const dataDir = resolveAuthDataDir(this.deps.dataDir);
    if (!dataDir) {
      return { status: 'not_configured' };
    }

    const prev = readCopilotAuthState(dataDir);
    if (opts.episodeId && prev.authLoss?.episodeId !== opts.episodeId) {
      return { status: 'already_sent' };
    }
    if (prev.ownerAlertSent && (!opts.episodeId || !prev.ownerAlertSent.episodeId || prev.ownerAlertSent.episodeId === opts.episodeId)) {
      return { status: 'already_sent' };
    }

    const startedEpisodeId = opts.episodeId ?? prev.authLoss?.episodeId;
    const episodeKey = `${dataDir}\0${startedEpisodeId ?? '__default__'}`;
    if (this.inFlightEpisodes.has(episodeKey)) return { status: 'in_flight' };

    const relay = this.deps.getRelay();
    if (!relay || !this.deps.isRelayConnected()) {
      return { status: 'relay_unavailable' };
    }

    const ownerPersonal = this.deps.resolveOwnerPersonal();
    if (!ownerPersonal || !ownerPersonal.serviceUrl?.trim()) {
      log.info('owner auth alert deferred: verified Owner 1:1 conversation unavailable', {
        reason: opts.reason,
      });
      return { status: 'owner_personal_unavailable' };
    }

    const startedLastAuthAt = prev.lastAuthenticatedAt ?? null;
    const startedBaseline = prev.authenticatedBaseline;
    const now = (this.deps.now ?? Date.now)();
    const text = formatOwnerAuthAlertMessage({ detail: opts.detail });
    const lastUser = this.deps.lastUserActor?.(ownerPersonal.id);
    const recipient = lastUser ? { id: lastUser.id, name: lastUser.name ?? undefined } : undefined;

    this.inFlightEpisodes.add(episodeKey);
    try {
      let res: MessageOutputResult;
      try {
        res = await relay.sendActivity({
          conversationId: ownerPersonal.id,
          serviceUrl: ownerPersonal.serviceUrl,
          tenantId: ownerPersonal.tenantId ?? undefined,
          recipient,
          conversationName: ownerPersonal.displayName?.trim() || undefined,
          activity: { type: 'message', text, textFormat: 'markdown' },
        });
      } catch (err) {
        const errMsg = err instanceof Error ? err.message : String(err);
        const errCode = (err && typeof err === 'object' && 'code' in err && typeof (err as { code?: unknown }).code === 'string')
          ? (err as { code: string }).code.trim().toUpperCase()
          : '';
        if (errCode === 'DELIVERY_UNCERTAIN' || errCode === 'TIMEOUT') {
          this.persistSentIfCurrent(dataDir, now, opts.reason, startedEpisodeId, startedLastAuthAt, startedBaseline);
          log.warn('owner auth alert delivery uncertain; suppressing duplicate retries', {
            reason: opts.reason,
            err: errMsg,
          });
          return { status: 'delivery_uncertain', error: errMsg };
        }
        log.warn('owner auth alert delivery failed', { reason: opts.reason, err: errMsg });
        return { status: 'send_failed', error: errMsg };
      }

      if (res.messageId && !res.error) {
        this.persistSentIfCurrent(dataDir, now, opts.reason, startedEpisodeId, startedLastAuthAt, startedBaseline);
        log.info('owner auth alert sent to Owner 1:1', {
          reason: opts.reason,
          conversationId: ownerPersonal.id,
          messageId: res.messageId,
        });
        return { status: 'sent', messageId: res.messageId };
      }

      const code = res.error?.code?.trim().toUpperCase() ?? '';
      const errMsg = res.error?.message ?? 'Unknown delivery error';
      if (code === 'DELIVERY_UNCERTAIN' || code === 'TIMEOUT') {
        this.persistSentIfCurrent(dataDir, now, opts.reason, startedEpisodeId, startedLastAuthAt, startedBaseline);
        log.warn('owner auth alert delivery uncertain; suppressing duplicate retries', {
          reason: opts.reason,
          code,
          err: errMsg,
        });
        return { status: 'delivery_uncertain', error: errMsg };
      }
      log.warn('owner auth alert rejected by relay', { reason: opts.reason, code, err: errMsg });
      return { status: 'send_failed', error: errMsg };
    } finally {
      this.inFlightEpisodes.delete(episodeKey);
    }
  }

  private persistSentIfCurrent(
    dataDir: string,
    at: number,
    reason: OwnerAuthAlertReason,
    episodeId: string | undefined,
    startedLastAuthAt: number | null,
    startedBaseline: boolean | undefined,
  ): void {
    const currentDataDir = resolveAuthDataDir(this.deps.dataDir);
    if (!currentDataDir || currentDataDir !== dataDir) {
      log.info('skipping ownerAlertSent persistence after active dataDir changed during send', {
        reason,
        episodeId: episodeId ?? null,
      });
      return;
    }
    const latest = readCopilotAuthState(dataDir);
    if (episodeId) {
      // Never stamp a stale send completion onto a recovered state or a newer sign-out episode.
      if (latest.authLoss?.episodeId !== episodeId) {
        log.info('skipping ownerAlertSent persistence for superseded or recovered auth-loss episode', {
          reason,
          episodeId,
          currentEpisodeId: latest.authLoss?.episodeId ?? null,
        });
        return;
      }
    } else if ((latest.lastAuthenticatedAt ?? null) !== startedLastAuthAt
      || latest.authenticatedBaseline !== startedBaseline) {
      log.info('skipping ownerAlertSent persistence after auth state changed during send', { reason });
      return;
    }
    writeCopilotAuthState(dataDir, {
      ...latest,
      ownerAlertSent: { at, reason, ...(episodeId ? { episodeId } : {}) },
    });
  }
}

export interface CopilotAuthHealthControllerDeps {
  dataDir: CopilotAuthDataDir;
  usesCustomProvider: () => boolean;
  probeAuth: () => Promise<CopilotAuthProbeInput>;
  invalidateAuthCache?: () => void;
  ownerAlerts: OwnerAuthAlertCoordinator;
  now?: () => number;
}

export interface RuntimeUnauthenticatedContext {
  raw: string;
  ownerOnlyAudience: boolean;
  source?: string;
}

/**
 * Unified coordinator for Copilot CLI auth probing and deduplicated Owner 1:1
 * alerting on unexpected sign-out (boot prewarm or definitive runtime failure).
 */
export class CopilotAuthHealthController {
  status: CopilotAuthProbeStatus;
  message: string | null = null;
  private statusDataDir: string | null = null;

  constructor(private readonly deps: CopilotAuthHealthControllerDeps) {
    this.status = deps.usesCustomProvider() ? 'not-applicable' : 'unknown';
  }

  private setState(status: CopilotAuthProbeStatus, message: string | null, dataDir: string | null = null): void {
    this.status = status;
    this.message = message;
    this.statusDataDir = dataDir;
  }

  private async applyProbe(
    probe: CopilotAuthProbeInput,
    context: {
      trigger: 'probe' | 'runtime-failure';
      ownerOnlyAudience?: boolean;
      source?: string;
      detail?: string;
    },
  ): Promise<CopilotAuthEvaluation> {
    const now = (this.deps.now ?? Date.now)();
    const statusMessage = probe.statusMessage?.trim() || context.detail?.trim() || null;

    if (probe.status === 'not-applicable' || probe.status === 'unknown') {
      this.setState(probe.status, null, null);
      return {
        status: probe.status,
        authLoss: null,
        isNewAuthLoss: false,
        recovered: false,
      };
    }

    const dataDir = resolveAuthDataDir(this.deps.dataDir);
    if (!dataDir) {
      this.setState('unknown', null, null);
      return {
        status: 'unknown',
        authLoss: null,
        isNewAuthLoss: false,
        recovered: false,
      };
    }

    this.setState(
      probe.status,
      probe.status === 'unauthenticated' ? (statusMessage ?? 'Not authenticated') : null,
      dataDir,
    );

    const evaluation = evaluateCopilotAuthProbe(
      dataDir,
      { status: probe.status, statusMessage },
      now,
    );

    if (evaluation.authLoss) {
      log.warn('Copilot authentication lost for previously signed-in bot', {
        trigger: context.trigger,
        episodeId: evaluation.authLoss.episodeId,
        statusMessage: evaluation.authLoss.statusMessage ?? null,
      });
      if (context.trigger === 'probe' || !context.ownerOnlyAudience || context.source === 'schedule') {
        await this.deps.ownerAlerts.notifyOnce({
          reason: context.trigger === 'probe' ? 'boot-auth-loss' : 'runtime-auth-loss',
          detail: evaluation.authLoss.statusMessage ?? statusMessage,
          episodeId: evaluation.authLoss.episodeId,
        });
      }
    } else if (evaluation.recovered) {
      log.info('Copilot authentication recovered');
    }

    return evaluation;
  }

  async refresh(opts?: { invalidateCache?: boolean }): Promise<CopilotAuthEvaluation> {
    if (this.deps.usesCustomProvider()) {
      return this.applyProbe({ status: 'not-applicable' }, { trigger: 'probe' });
    }
    if (!resolveAuthDataDir(this.deps.dataDir)) {
      this.setState('unknown', null, null);
      return {
        status: 'unknown',
        authLoss: null,
        isNewAuthLoss: false,
        recovered: false,
      };
    }
    if (opts?.invalidateCache) {
      this.deps.invalidateAuthCache?.();
    }
    try {
      const probe = await this.deps.probeAuth();
      return await this.applyProbe(probe, { trigger: 'probe' });
    } catch (err) {
      log.warn('Copilot auth health probe failed (non-fatal)', {
        err: err instanceof Error ? err.message : String(err),
      });
      return this.applyProbe({ status: 'unknown' }, { trigger: 'probe' });
    }
  }

  async handleRuntimeUnauthenticatedFailure(
    info: RuntimeUnauthenticatedContext,
  ): Promise<CopilotAuthEvaluation> {
    if (this.deps.usesCustomProvider()) {
      return this.applyProbe({ status: 'not-applicable' }, { trigger: 'runtime-failure' });
    }
    if (!resolveAuthDataDir(this.deps.dataDir)) {
      this.setState('unknown', null, null);
      return {
        status: 'unknown',
        authLoss: null,
        isNewAuthLoss: false,
        recovered: false,
      };
    }
    this.deps.invalidateAuthCache?.();
    try {
      const probe = await this.deps.probeAuth();
      return await this.applyProbe(probe, {
        trigger: 'runtime-failure',
        ownerOnlyAudience: info.ownerOnlyAudience,
        source: info.source,
        detail: info.raw,
      });
    } catch (err) {
      log.warn('Copilot auth re-probe after runtime unauthenticated failure failed (non-fatal)', {
        err: err instanceof Error ? err.message : String(err),
      });
      return this.applyProbe({ status: 'unknown' }, {
        trigger: 'runtime-failure',
        ownerOnlyAudience: info.ownerOnlyAudience,
        source: info.source,
        detail: info.raw,
      });
    }
  }

  async flushPendingAlert(): Promise<OwnerAuthAlertOutcome | null> {
    if (this.deps.usesCustomProvider()) {
      this.setState('not-applicable', null, null);
      return null;
    }
    const dataDir = resolveAuthDataDir(this.deps.dataDir);
    if (!dataDir || this.status !== 'unauthenticated' || this.statusDataDir !== dataDir) {
      return null;
    }
    const authLoss = readCopilotAuthLoss(dataDir);
    if (!authLoss) return null;
    return this.deps.ownerAlerts.notifyOnce({
      reason: 'boot-auth-loss',
      detail: authLoss.statusMessage,
      episodeId: authLoss.episodeId,
    });
  }

  recordExplicitLogout(): void {
    const dataDir = resolveAuthDataDir(this.deps.dataDir);
    if (dataDir) {
      recordCopilotExplicitLogout(dataDir);
    }
    this.setState('unauthenticated', 'Signed out by owner', dataDir);
  }
}
