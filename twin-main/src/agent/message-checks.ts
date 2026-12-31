// Copyright (c) Microsoft Corporation.
// Licensed under the MIT License.

import { randomUUID } from 'node:crypto';
import { z } from 'zod';
import type { EventsRepo, EventRow } from '../repo/events.js';
import { MessageReviewer, type ReviewSource, type ReviewCacheUsage, type ReviewVerdict } from './message-review.js';
import type { IncrementalCredits, TurnCreditUsage } from '../repo/user-telemetry.js';
import { authorizationSnapshot } from './authorization-records.js';
import { getLogger } from '../log.js';
import { reviewPeerReplyReceipts } from './peer-receipts.js';
import { ReviewFault, reviewPublicFailure, type ReviewPublicFailure } from './review-errors.js';

const log = getLogger('message-checks');

export const DAILY_AUDIT_TIME_RE = /^([01]\d|2[0-3]):[0-5]\d$/;
export const DEFAULT_DAILY_AUDIT_TIME = '09:00';
export const DAILY_AUDIT_COST_CONSENT = 'isolated-posthoc-audit-v1' as const;

// General-availability Reviewer models verified with zero outbound leaks, zero
// tool-attempt violations, and zero deadlines in outbound review benchmarks.
export const VERIFIED_REVIEWER_MODELS = Object.freeze([
  'gpt-6.3-astra',
  'gpt-6.2-astra',
  'gpt-6.2-sol',
  'gpt-6.1-sol',
  'gpt-6.1-terra',
  'gpt-6-astra',
  'gpt-6-sol',
  'gpt-6-luna',
  'gpt-5.6-sol',
  'gpt-5.6-luna',
  'gpt-5.3-codex',
  'mai-code-2',
  'gemini-4-hydrogen',
  'gemini-4-neon',
] as const);

const VERIFIED_REVIEWER_MODEL_SET = new Set<string>(VERIFIED_REVIEWER_MODELS);

export function normalizeConcreteReviewerModel(value: string | null | undefined): string | null {
  if (typeof value !== 'string') return null;
  const trimmed = value.trim();
  return !trimmed || trimmed === 'auto' || trimmed === 'fusion' ? null : trimmed;
}

export function allowedReviewerModels(currentMainModel?: string | null): string[] {
  const main = normalizeConcreteReviewerModel(currentMainModel);
  if (!main) return [...VERIFIED_REVIEWER_MODELS];
  return [main, ...VERIFIED_REVIEWER_MODELS.filter(model => model !== main)];
}

export function isAllowedReviewerModel(model: string, currentMainModel?: string | null): boolean {
  const concrete = normalizeConcreteReviewerModel(model);
  if (!concrete) return false;
  const main = normalizeConcreteReviewerModel(currentMainModel);
  return VERIFIED_REVIEWER_MODEL_SET.has(concrete) || (main !== null && concrete === main);
}

export const MessageCheckConfig = z.object({
  mode: z.enum(['off', 'on', 'per-conv']).default('off'),
  retryRejectedOutput: z.boolean().optional(),
  reviewerModel: z.string().trim().min(1).refine(model => model !== 'auto' && model !== 'fusion',
    'Choose a concrete Reviewer model, or follow the business session.').optional(),
  dailyAuditEnabled: z.boolean().optional(),
  dailyAuditTime: z.string().trim().regex(DAILY_AUDIT_TIME_RE,
    'Choose a valid 24-hour local time (HH:MM).').optional(),
  dailyAuditModel: z.string().trim().min(1).refine(model => model !== 'auto' && model !== 'fusion',
    'Choose a concrete audit model, or use the default model.').optional(),
}).strict();
export type MessageCheckConfig = z.infer<typeof MessageCheckConfig>;
export const StoredMessageCheckConfig = MessageCheckConfig.extend({
  costConsent: z.enum(['full-context-same-model-v2', 'fork-authorization-records-v2', 'fork-authorization-retry-v1', 'selected-reviewer-model-v1']).optional(),
  defaultedFromSecurityMode: z.literal(true).optional(),
  dailyAuditCostConsent: z.enum([DAILY_AUDIT_COST_CONSENT]).optional(),
  legacyConversationId: z.string().optional(),
});
export type StoredMessageCheckConfig = z.infer<typeof StoredMessageCheckConfig>;
const PreviousMessageCheckConfig = StoredMessageCheckConfig.extend({
  contextMode: z.enum(['full-context', 'authorization-records']).optional(),
  costConsent: z.enum(['full-context-same-model-v2', 'authorization-records-same-model-v1', 'fork-authorization-records-v2', 'fork-authorization-retry-v1', 'selected-reviewer-model-v1']).optional(),
});
export interface MessageCheckOutcome {
  publicFailure?: ReviewPublicFailure;
  technicalFailure?: boolean;
  attemptedTools?: string[];
  verdict: 'pass' | 'needs_review' | 'check_unknown';
  code: string;
  reason?: string;
  publicReasonCode?: ReviewVerdict['publicReasonCode'];
  authorizationVersion?: string;
  cache?: ReviewCacheUsage;
  billingAttemptId?: string;
}

interface MessageCheckInput {
  conversationId: string; eventId: string; text: string; context: string;
  businessSessionId?: string; model?: string; timeoutMs?: number; deadlineAt?: number; recheckOf?: string;
  ownerAadId?: string;
  getAuthorizationSnapshot?: () => ReturnType<typeof authorizationSnapshot>;
  legacySession?: boolean;
  source?: ReviewSource;
  onUpdated?: (event: EventRow) => void;
  identityId?: string | null;
  captureDecision?: boolean;
  ownerTargeted?: boolean;
}

/** Each review has its own audit; publication owns bounded freshness recovery. */
export class MessageChecks {
  private config: StoredMessageCheckConfig;
  private requiresAuthorizationConsent = false;
  private requiresDailyAuditConsent = false;
  private followsDefault: boolean;
  private writes = Promise.resolve();
  private readonly pendingChecks = new Set<Promise<MessageCheckOutcome>>();
  private closing = false;

  constructor(
    private readonly events: EventsRepo,
    config: unknown = {},
    private readonly reviewer = new MessageReviewer(),
    private readonly persist: (config: StoredMessageCheckConfig | undefined) => Promise<void> = async () => {
      throw new Error('Message check settings storage is unavailable.');
    },
    private readonly recordCredits?: (usage: TurnCreditUsage) => void,
    private readonly defaultEnabled: () => boolean = () => true,
    private readonly getCurrentMainModel: () => string | null | undefined = () => undefined,
  ) {
    this.followsDefault = typeof config === 'object' && config !== null && Object.keys(config).length === 0;
    const legacy = z.object({ outbound: z.boolean(), conversationId: z.string().optional() }).passthrough().safeParse(config);
    // Old consent was for one conversation and a dedicated model, not global review.
    if (legacy.success) {
      this.config = { mode: 'off', ...(legacy.data.outbound ? { legacyConversationId: legacy.data.conversationId ?? '' } : {}) };
    } else {
      const { contextMode, costConsent, defaultedFromSecurityMode, dailyAuditCostConsent, ...scope } = PreviousMessageCheckConfig.parse(config);
      const validSecurityModeDefault = defaultedFromSecurityMode === true && scope.mode === 'on' && !scope.reviewerModel;
      this.config = { ...scope, ...((costConsent === 'full-context-same-model-v2'
        && (contextMode === undefined || contextMode === 'full-context')
        || costConsent === 'fork-authorization-records-v2'
        && (contextMode === undefined || contextMode === 'authorization-records')
        || costConsent === 'fork-authorization-retry-v1' && contextMode === undefined
        || costConsent === 'selected-reviewer-model-v1' && scope.reviewerModel && contextMode === undefined)
        ? { costConsent } : {}),
      ...(validSecurityModeDefault && !costConsent ? { defaultedFromSecurityMode: true as const } : {}),
      ...(dailyAuditCostConsent === DAILY_AUDIT_COST_CONSENT ? { dailyAuditCostConsent } : {}) };
      if (this.config.reviewerModel && costConsent !== 'selected-reviewer-model-v1'
        || this.config.retryRejectedOutput
          && costConsent !== 'fork-authorization-retry-v1' && costConsent !== 'selected-reviewer-model-v1') {
        delete this.config.costConsent;
      }
      const activeViaSecurityModeDefault = this.config.defaultedFromSecurityMode === true
        && this.config.mode === 'on'
        && !this.config.reviewerModel;
      if (this.config.mode !== 'off' && !this.config.costConsent && !activeViaSecurityModeDefault) {
        this.requiresAuthorizationConsent = true;
        log.warn('Message checks lack a supported prior processing and cost approval',
          { previousMode: this.config.mode });
        this.config.mode = 'off';
      }
      if (this.config.dailyAuditEnabled && this.config.dailyAuditCostConsent !== DAILY_AUDIT_COST_CONSENT) {
        this.requiresDailyAuditConsent = true;
        log.warn('Daily activity audit lacks a supported prior processing and cost approval');
        this.config.dailyAuditEnabled = false;
      }
    }
  }

  async shutdown(): Promise<void> {
    this.closing = true;
    await this.reviewer.shutdown();
    while (this.pendingChecks.size) await Promise.all(this.pendingChecks);
  }

  currentMainModel(): string | null {
    try {
      return normalizeConcreteReviewerModel(this.getCurrentMainModel());
    } catch {
      return null;
    }
  }

  allowedReviewerModels(): string[] {
    return allowedReviewerModels(this.currentMainModel());
  }

  isAllowedReviewerModel(model: string): boolean {
    return isAllowedReviewerModel(model, this.currentMainModel());
  }

  status(): StoredMessageCheckConfig & {
    requiresAuthorizationConsent?: true;
    requiresDailyAuditConsent?: true;
    defaultedFromDogfood?: true;
    reviewerModelUnsupported?: true;
  } {
    if (this.followsDefault && this.defaultEnabled()) {
      return { mode: 'on', retryRejectedOutput: true, defaultedFromDogfood: true };
    }
    const reviewerModelUnsupported = this.config.reviewerModel !== undefined
      && !this.isAllowedReviewerModel(this.config.reviewerModel);
    return {
      ...this.config,
      ...(this.requiresAuthorizationConsent ? { requiresAuthorizationConsent: true as const } : {}),
      ...(this.requiresDailyAuditConsent ? { requiresDailyAuditConsent: true as const } : {}),
      ...(reviewerModelUnsupported ? { reviewerModelUnsupported: true as const } : {}),
    };
  }

  /** Return true when applying `value` would be accepted by `configure(value, false)` without new cost consent. */
  canApplyWithoutConsent(value: unknown): boolean {
    const parsed = MessageCheckConfig.safeParse(value);
    if (!parsed.success) return false;
    const config = parsed.data;
    if (config.mode === 'off') return true;
    const disallowed = config.reviewerModel !== undefined && !this.isAllowedReviewerModel(config.reviewerModel);
    if (disallowed) return false;
    if (
      this.followsDefault
      && this.defaultEnabled()
      && config.mode === 'on'
      && config.retryRejectedOutput === true
      && config.reviewerModel === undefined
    ) {
      return true;
    }
    return Boolean(
      this.config.costConsent
      && (this.config.mode === 'on'
        || (this.config.mode === 'per-conv' && config.mode === 'per-conv'))
      && config.reviewerModel === this.config.reviewerModel
      && (!config.retryRejectedOutput
        || (this.config.retryRejectedOutput === true
          && (this.config.costConsent === 'fork-authorization-retry-v1'
            || this.config.costConsent === 'selected-reviewer-model-v1'))),
    );
  }

  hasValidConsent(requireRetry = false): boolean {
    const status = this.status();
    if (status.defaultedFromDogfood) return true;
    if (!status.costConsent) return false;
    if (requireRetry) {
      return status.costConsent === 'fork-authorization-retry-v1'
        || status.costConsent === 'selected-reviewer-model-v1';
    }
    return true;
  }

  /** Capture exact stored state (including `followsDefault` absence) for atomic rollback. */
  snapshotStored(): {
    followsDefault: boolean;
    config: StoredMessageCheckConfig;
    requiresAuthorizationConsent: boolean;
    requiresDailyAuditConsent: boolean;
  } {
    return {
      followsDefault: this.followsDefault,
      config: { ...this.config },
      requiresAuthorizationConsent: this.requiresAuthorizationConsent,
      requiresDailyAuditConsent: this.requiresDailyAuditConsent,
    };
  }

  /** Restore a prior snapshot from `snapshotStored()` without fabricating consent. */
  async restoreStored(snapshot: {
    followsDefault: boolean;
    config: StoredMessageCheckConfig;
    requiresAuthorizationConsent: boolean;
    requiresDailyAuditConsent: boolean;
  }): Promise<void> {
    const write = this.writes.then(async () => {
      await this.persist(snapshot.followsDefault ? undefined : { ...snapshot.config });
      this.followsDefault = snapshot.followsDefault;
      this.config = { ...snapshot.config };
      this.requiresAuthorizationConsent = snapshot.requiresAuthorizationConsent;
      this.requiresDailyAuditConsent = snapshot.requiresDailyAuditConsent;
    });
    this.writes = write.catch(() => {});
    await write;
  }

  enabled(_conversationId: string, conversationEnabled = false): boolean {
    const { mode } = this.status();
    return mode === 'on' || (mode === 'per-conv' && conversationEnabled);
  }

  authorizationVersion(conversationId: string, ownerAadId: string): string {
    return authorizationSnapshot(this.events, conversationId, ownerAadId).version;
  }

  async configure(
    value: unknown,
    acknowledgeCost: boolean,
    acknowledgeDailyAuditCost = false,
    options?: { fromSecurityModeDefault?: boolean },
  ): Promise<void> {
    const config = MessageCheckConfig.parse(value);
    const write = this.writes.then(async () => {
      const disallowed = config.reviewerModel !== undefined && !this.isAllowedReviewerModel(config.reviewerModel);
      if (disallowed && (config.mode !== 'off' || config.reviewerModel !== this.config.reviewerModel)) {
        throw new Error('Choose a verified Reviewer model, the current main model, or follow the business session.');
      }
      const effectiveConfig: MessageCheckConfig = disallowed && config.mode === 'off'
        ? (() => {
            const { reviewerModel: _dropped, ...rest } = config;
            return rest;
          })()
        : config;
      const approvedScope = this.config.costConsent && (this.config.mode === 'on'
        || this.config.mode === 'per-conv' && effectiveConfig.mode === 'per-conv')
        && effectiveConfig.reviewerModel === this.config.reviewerModel
        && (!effectiveConfig.retryRejectedOutput || this.config.retryRejectedOutput === true
          && (this.config.costConsent === 'fork-authorization-retry-v1'
            || this.config.costConsent === 'selected-reviewer-model-v1'));
      const useSecurityModeDefault = !acknowledgeCost
        && !approvedScope
        && options?.fromSecurityModeDefault === true
        && effectiveConfig.mode === 'on'
        && !effectiveConfig.reviewerModel;
      if (effectiveConfig.mode !== 'off' && !acknowledgeCost && !approvedScope && !useSecurityModeDefault) {
        throw new Error('Approve authorization records, full-history fork processing and additional Copilot costs.');
      }
      const approvedDailyAudit = this.config.dailyAuditCostConsent === DAILY_AUDIT_COST_CONSENT
        && this.config.dailyAuditEnabled === true
        && effectiveConfig.dailyAuditModel === this.config.dailyAuditModel;
      if (effectiveConfig.dailyAuditEnabled === true && !acknowledgeDailyAuditCost && !approvedDailyAudit) {
        throw new Error('Approve isolated post-hoc activity analysis and additional Copilot costs.');
      }
      const stored: StoredMessageCheckConfig = {
        ...effectiveConfig,
        ...(effectiveConfig.mode !== 'off' ? (
          useSecurityModeDefault
            ? { defaultedFromSecurityMode: true as const }
            : {
                costConsent: acknowledgeCost
                  ? effectiveConfig.reviewerModel ? 'selected-reviewer-model-v1' as const
                    : effectiveConfig.retryRejectedOutput ? 'fork-authorization-retry-v1' as const : 'fork-authorization-records-v2' as const
                  : this.config.costConsent,
              }
        ) : {}),
        ...(effectiveConfig.dailyAuditEnabled === true ? {
          dailyAuditCostConsent: DAILY_AUDIT_COST_CONSENT,
        } : {}),
      };
      await this.persist(stored);
      this.config = stored;
      this.followsDefault = false;
      this.requiresAuthorizationConsent = false;
      this.requiresDailyAuditConsent = false;
    });
    this.writes = write.catch(() => {});
    await write;
  }

  check(input: MessageCheckInput): Promise<MessageCheckOutcome> {
    if (this.closing) {
      log.warn('message check rejected during shutdown', { conversationId: input.conversationId });
      return Promise.resolve({ verdict: 'check_unknown', code: 'provider_error', reason: 'Message checks are shutting down.' });
    }
    const pending = this.checkOne(input);
    this.pendingChecks.add(pending);
    void pending.then(
      () => { this.pendingChecks.delete(pending); },
      error => {
        this.pendingChecks.delete(pending);
        log.error('message check finalization failed', { conversationId: input.conversationId, error: String(error) });
      },
    );
    return pending;
  }

  private async checkOne(input: MessageCheckInput): Promise<MessageCheckOutcome> {
    const id = `check_${randomUUID()}`;
    const startedAt = Date.now();
    const businessSessionId = input.businessSessionId;
    const reviewerModel = this.status().reviewerModel;
    const concreteBusinessModel = normalizeConcreteReviewerModel(input.model);
    const disallowedReviewerModel = reviewerModel !== undefined
      && !this.isAllowedReviewerModel(reviewerModel)
      && reviewerModel !== concreteBusinessModel;
    const model = disallowedReviewerModel ? undefined : (reviewerModel ?? input.model);
    const identityId = input.identityId ?? null;
    const decisionInput = input.captureDecision ? {
      businessSessionId: input.businessSessionId ?? null,
      candidate: input.text,
      context: input.context,
    } : undefined;
    const attribution = { identityId, status: identityId ? 'attributed' : 'unattributed' };
    const legacySession = input.legacySession === true;
    const snapshot = !legacySession && input.ownerAadId
      ? input.getAuthorizationSnapshot?.() ?? authorizationSnapshot(this.events, input.conversationId, input.ownerAadId) : undefined;
    const notify = (row: EventRow | undefined): void => {
      if (row) { try { input.onUpdated?.(row); } catch { /* subscribers do not control publication */ } }
    };
    const audit = this.events.append({
      id, conversationId: input.conversationId, source: 'system', actorKind: 'system',
      kind: 'messageCheck', fedToModel: input.ownerTargeted ? 0 : 1,
      raw: { messageCheck: { eventId: input.eventId, model: reviewerModel ?? model ?? null,
        businessModel: input.model ?? null, legacySession,
        ...(input.recheckOf ? { recheckOf: input.recheckOf } : {}),
        ...(snapshot ? { authorizationVersion: snapshot.version, authorizationRecordIds: snapshot.records.map(row => row.id) } : {}),
        verdict: 'check_unknown', code: 'checking', credits: { status: 'unknown' }, attribution } },
    });
    const updateCandidate = (patch: Record<string, unknown>): void => {
      const row = this.events.updateCandidateRai(input.eventId, id, patch, input.recheckOf);
      notify(row);
    };
    updateCandidate({ state: 'checking', code: 'checking', credits: { status: 'unknown' }, cache: undefined, attribution });
    notify(audit);
    let result: MessageCheckOutcome & { credits: IncrementalCredits; attemptId?: string } = disallowedReviewerModel
      ? { verdict: 'check_unknown' as const, code: 'reviewer_model_not_allowed',
        publicFailure: reviewPublicFailure(new ReviewFault('REVIEW_MODEL_NOT_SUPPORTED'), {
          stage: 'review_admission', model: reviewerModel, businessModel: input.model,
        }),
        reason: `The configured Reviewer model (${reviewerModel}) is not in the supported Reviewer model list. Select a verified Reviewer model, the current main model, or follow the business session in Settings.`,
        credits: { status: 'unknown' as const } }
      : !businessSessionId || !model || !input.source
      || input.source.sessionId !== businessSessionId
      || !legacySession && !snapshot
      ? { verdict: 'check_unknown' as const, code: 'source_session_unavailable',
        publicFailure: reviewPublicFailure(new ReviewFault('REVIEW_SOURCE_UNAVAILABLE'), {
          stage: 'review_admission', model, businessModel: input.model,
        }),
        reason: [
          !businessSessionId && 'No business SDK session ID is available.',
          !model && 'No concrete Reviewer model is available.',
          !input.source && 'The business review source is unavailable.',
          input.source && input.source.sessionId !== businessSessionId && 'The source and business session IDs differ.',
          !legacySession && !snapshot && 'A verified Owner authorization snapshot is unavailable.',
        ].filter(Boolean).join('\n'),
        credits: { status: 'unknown' as const } }
      : await this.reviewer.check({ direction: 'outbound', text: input.text, context: input.context,
        ...(snapshot ? { authorizationRecords: snapshot.records } : {}) },
        { model, businessModel: input.model, businessSessionId, source: { ...input.source,
          peerReceipts: async () => {
            const receipts = reviewPeerReplyReceipts(this.events, input.conversationId, businessSessionId);
            if (receipts.length) {
              const raw = JSON.parse(this.events.get(id)!.rawJson);
              this.events.updateRaw(id, { ...raw, messageCheck: { ...raw.messageCheck,
                peerReceiptEventIds: [...new Set(receipts.map(receipt => receipt.receiptEventId))] } });
            }
            return receipts;
          },
        }, legacySession, independentModel: reviewerModel !== undefined, timeoutMs: input.timeoutMs, deadlineAt: input.deadlineAt,
          onCredits: credits => {
            this.events.updateMessageCheckCredits(id, credits);
            updateCandidate({ credits });
          },
          onUsageComplete: (credits, cache) => {
            this.events.updateMessageCheckCredits(id, credits);
            updateCandidate({ credits });
            if (cache) {
              const current = this.events.get(id)!;
              const raw = JSON.parse(current.rawJson);
              this.events.updateRaw(id, { ...raw, messageCheck: { ...raw.messageCheck, cache } });
              updateCandidate({ cache });
            }
            if (credits.status === 'complete' && identityId) this.recordCredits?.({
              conversationId: input.conversationId, turnId: id, startedAt,
              finishedAt: Date.now(), creditNano: credits.creditNano, identityId,
            });
          },
        });
    if (result.billingAttemptId) {
      const current = this.events.get(id)!;
      const raw = JSON.parse(current.rawJson);
      this.events.updateRaw(id, { ...raw, messageCheck: { ...raw.messageCheck,
        attemptId: result.attemptId ?? null, billingAttemptId: result.billingAttemptId } });
    }
    if (decisionInput) {
      const current = this.events.get(id)!;
      const raw = JSON.parse(current.rawJson);
      this.events.updateRaw(id, { ...raw, messageCheck: { ...raw.messageCheck, decision: {
        attemptId: result.attemptId ?? null,
        ...decisionInput,
        verdict: result.verdict,
        code: result.code,
        reason: result.reason ?? null,
      } } });
    }
    if (result.code === 'completed' && snapshot && input.ownerAadId
      && (input.getAuthorizationSnapshot?.().version
        ?? this.authorizationVersion(input.conversationId, input.ownerAadId)) !== snapshot.version) {
      result = { ...result, verdict: 'check_unknown', code: 'authorization_records_changed',
        publicFailure: reviewPublicFailure(new ReviewFault('REVIEW_AUTHORIZATION_CHANGED'),
          { stage: 'publication_guard', model, businessModel: input.model }),
        reason: 'Owner authorization records changed during review. The previous review result was discarded and the draft was not sent.' };
    }
    this.events.finishMessageCheck(id, input.ownerTargeted
      ? { verdict: result.verdict, code: result.code } : result);
    this.events.updateMessageCheckCredits(id, result.credits);
    updateCandidate({ state: result.verdict, code: result.code, credits: result.credits, cache: result.cache });
    const finishedAudit = this.events.get(id);
    notify(finishedAudit);
    return { verdict: result.verdict, code: result.code, cache: result.cache,
      ...(result.technicalFailure && ['provider_error', 'deadline', 'invalid_result'].includes(result.code)
        ? { technicalFailure: true } : {}),
      ...(result.attemptedTools?.length ? { attemptedTools: result.attemptedTools } : {}),
      ...(result.publicFailure ? { publicFailure: result.publicFailure } : {}),
      ...(result.billingAttemptId ? { billingAttemptId: result.billingAttemptId } : {}),
      ...(result.reason ? { reason: result.reason } : {}),
      ...(result.code === 'completed' && result.publicReasonCode ? { publicReasonCode: result.publicReasonCode } : {}),
      ...(snapshot ? { authorizationVersion: snapshot.version } : {}) };
  }
}
