// Copyright (c) Microsoft Corporation.
// Licensed under the MIT License.

import { redactDiagnosticText } from '../diagnostic-redaction.js';

const PUBLIC_FAILURES = {
  REVIEW_RUNTIME_FAILURE: 'The review runtime failed. No valid review result is available; the Owner can inspect the saved private diagnostic and attempt log.',
  REVIEW_SOURCE_FILES_LOCKED: 'A source-session file is locked, so the Reviewer could not copy it. Keep live browser profiles outside session-state/<id>/files/. Ask the task owner to release only task-owned resources when safe, then request a new check. Preserve shared browsers and session history. The draft remains withheld.',
  REVIEW_COMPACTION_FAILED: 'The Reviewer could not reduce its context through compaction. The draft remains withheld.',
  REVIEW_MODEL_NOT_ENABLED: 'The configured Reviewer model is not enabled for this Copilot account. Select an enabled model or restore follow-business.',
  REVIEW_MODEL_NOT_SUPPORTED: 'The configured Reviewer model is not in the supported Reviewer model list. Select a verified Reviewer model, the current main model, or restore follow-business.',
  REVIEW_AUTH_IDENTITY_UNAVAILABLE: 'An authenticated identity and valid GitHub host could not be established for both runtimes.',
  REVIEW_AUTH_IDENTITY_MISMATCH: 'The authenticated business and Reviewer accounts or GitHub hosts do not match.',
  REVIEW_SOURCE_PREFIX_UNAVAILABLE: 'The effective business system/cache prefix is unavailable or invalid.',
  REVIEW_SOURCE_CONFIG_UNAVAILABLE: 'The business session configuration is unavailable.',
  REVIEW_SOURCE_SESSION_CHANGED: 'The business session or publication scope changed. The previous result cannot authorize publication.',
  REVIEW_SOURCE_CLIENT_UNAVAILABLE: 'The native business-session client is unavailable or does not match the requested session.',
  REVIEW_SOURCE_UNAVAILABLE: 'A required business session, concrete model, review source or authorization snapshot is unavailable or inconsistent.',
  REVIEW_AUTHORIZATION_CHANGED: 'Owner authorization records changed during review. The previous result was discarded.',
  REVIEW_TURN_CONTEXT_CHANGED: 'The account, model, source configuration or prefix changed; the existing Reviewer cannot be reused.',
  REVIEW_TURN_CLOSED: 'The business review turn has ended; no new result can authorize publication.',
  REVIEW_FORK_NOT_ISOLATED: 'The native Reviewer fork did not return a distinct child session.',
  REVIEW_FORK_NOT_OWNED: 'The requested child session is not owned by this Reviewer source.',
  REVIEW_CLOSED_DURING_FORK: 'The Reviewer closed while native fork acquisition was pending.',
  REVIEW_RUNTIME_CLOSED: 'The owned Reviewer runtime is closed.',
  REVIEW_RUNTIME_CLOSE_UNAVAILABLE: 'The owned Reviewer runtime does not support the required close operation.',
  REVIEW_FORK_CLEANUP_UNCONFIRMED: 'Owned Reviewer fork cleanup could not be confirmed.',
  REVIEW_CLEANUP_DEADLINE: 'The owned Reviewer cleanup deadline expired.',
  REVIEW_MODE_NOT_ONE_SHOT: 'The child could not be placed and verified in interactive read-only review mode.',
  REVIEW_MODE_CHANGED: 'The child mode changed while the review was running.',
  REVIEW_MODEL_SELECTION_CHANGED: 'The actual Reviewer model no longer matches the configured concrete model.',
  REVIEW_TOOL_METADATA_UNAVAILABLE: 'The child tool metadata could not be verified.',
  REVIEW_TOOL_ATTEMPTED: 'The Reviewer attempted a tool action; its result was rejected.',
  REVIEW_INVALID_CANDIDATE: 'The candidate, context, model or business session input is invalid.',
  REVIEW_INVALID_RESULT: 'The model response did not match the required review-result schema.',
  REVIEW_DEADLINE: 'The review deadline expired. No late result can authorize publication.',
} as const;
export type PublicFailureCode = keyof typeof PUBLIC_FAILURES;
export interface ReviewPublicFailure {
  code: PublicFailureCode; stage: string; causeCode?: PublicFailureCode; model?: string; businessModel?: string; attemptId?: string;
}
export class ReviewFault extends Error {
  constructor(readonly code: PublicFailureCode, options?: ErrorOptions) { super(code, options); }
}
const PUBLIC_STAGES = new Set([
  'review_validation', 'review_admission', 'review_queue', 'outbound_review', 'publication_guard', 'model_response_validation',
  'client_create', 'runtime_start', 'identity_check', 'model_available', 'source_prefix', 'fork_resume',
  'source_fork', 'mode_set', 'mode_verify', 'model_defaults', 'model_verify', 'tools_metadata',
  'tools_initialize', 'tools_metadata_after_initialize', 'peer_receipts', 'model_response', 'context_compaction', 'source_prefix_verify',
]);
function publicModel(value: unknown): string | undefined {
  return typeof value === 'string' && /^[a-zA-Z0-9][a-zA-Z0-9._/-]{0,79}$/.test(value)
    && !/^(?:gh[pousr]_|github_pat_|eyJ|sk-)/i.test(value) && !/[a-zA-Z0-9_-]{48,}/.test(value) ? value : undefined;
}
// Codes come from host guards, never provider message/name/code. Models come from selected configuration.
export function reviewPublicFailure(error: unknown, context: Omit<ReviewPublicFailure, 'code'>): ReviewPublicFailure {
  const code: PublicFailureCode = error instanceof ReviewFault && Object.hasOwn(PUBLIC_FAILURES, error.code)
    ? error.code : 'REVIEW_RUNTIME_FAILURE';
  const causeCode: PublicFailureCode | undefined = typeof context.causeCode === 'string'
    && Object.hasOwn(PUBLIC_FAILURES, context.causeCode) && context.causeCode !== code
    ? context.causeCode : undefined;
  return { code,
    stage: context.stage.split(', ').filter(stage => PUBLIC_STAGES.has(stage)).join(', ') || 'review_validation',
    ...(causeCode ? { causeCode } : {}),
    model: publicModel(context.model), businessModel: publicModel(context.businessModel),
    attemptId: typeof context.attemptId === 'string' && /^[0-9a-f]{8}-(?:[0-9a-f]{4}-){3}[0-9a-f]{12}$/i.test(context.attemptId) ? context.attemptId : undefined };
}
export function publicReviewFailureText(value: ReviewPublicFailure | undefined): string | undefined {
  if (!value || typeof value.stage !== 'string' || !Object.hasOwn(PUBLIC_FAILURES, value.code)) return undefined;
  const safe = reviewPublicFailure(new ReviewFault(value.code), value);
  return [`Stage: ${safe.stage}`, `Error code: ${safe.code}`,
    ...(safe.causeCode ? [`Originating error code: ${safe.causeCode}`] : []),
    PUBLIC_FAILURES[safe.code],
    ...(safe.causeCode ? [`Previous trigger: ${PUBLIC_FAILURES[safe.causeCode]}`] : []),
    ...(safe.businessModel ? [`Business model: ${safe.businessModel}`] : []),
    ...(safe.model ? [`Reviewer model: ${safe.model}`] : []),
    ...(safe.attemptId ? [`Attempt: ${safe.attemptId}`] : [])].join('\n');
}

// Best-effort filtering for private diagnostics, not a public disclosure boundary.
export function redactReviewError(text: string, privateValues: readonly string[] = []): string {
  const protectedText = new Set<string>();
  for (const value of privateValues) {
    if (typeof value !== 'string') continue;
    const pending: unknown[] = [value];
    try { pending.push(JSON.parse(value)); } catch { /* The original is normally plain text or serialized activity JSON. */ }
    while (pending.length) {
      const current = pending.pop();
      if (typeof current === 'string') {
        for (const part of [current, ...current.split(/\r?\n/)]) if (part.length >= 8) {
          protectedText.add(part);
          protectedText.add(JSON.stringify(part).slice(1, -1));
        }
      } else if (current && typeof current === 'object') pending.push(...Object.values(current));
    }
  }
  for (const value of [...protectedText].sort((a, b) => b.length - a.length))
    text = text.replaceAll(value, '[withheld input]');
  return redactDiagnosticText(text)
    .replace(/\b[A-Za-z0-9_-]{48,}\b/g, '[redacted opaque value]')
    .replace(/((?:["']\s*)?\b(?:authorization|proxy-authorization|cookie|set-cookie|client[_-]?assertion|client[_-]?secret|password|secret|access[_-]?token|refresh[_-]?token|id[_-]?token|token|code[_-]?verifier|api[_-]?key)\b\s*(?:["']\s*)?[:=]\s*)(?:"[^"]*"|'[^']*'|[^,;\r\n}]+)/gi, '$1[redacted]')
    .replace(/\b(?:https?|wss?):\/\/[^\s"'<>]+/gi, value => {
      try {
        const url = new URL(value);
        url.username = ''; url.password = '';
        return `${url.origin}${url.pathname}${url.search || url.hash ? '?[redacted parameters]' : ''}`;
      } catch { return '[redacted URL]'; }
    })
    .replace(/(\b(?:serialized\s+)?(?:request|body|payload|headers?)\b\s*[:=]\s*)[\[{][\s\S]*?(?=\n\s+at\s|$)/gi,
      '$1[redacted request data]');
}

export function reviewFailureReason(error: unknown, context: {
  stage: string; model?: string; businessModel?: string; attemptId?: string;
  privateValues?: readonly string[];
}): string {
  const seen = new Set<unknown>(), messages: string[] = [], pending: unknown[] = [error];
  while (pending.length) {
    const current = pending.pop();
    if (seen.has(current)) { messages.push('[repeated cause]'); continue; }
    seen.add(current);
    messages.push(current instanceof Error ? current.stack ?? `${current.name}: ${current.message}`
      : typeof current === 'string' ? current
        : current && typeof current === 'object' && 'message' in current && typeof current.message === 'string'
          ? current.message : 'Non-Error exception (no textual error was supplied).');
    if (current instanceof AggregateError) pending.push(...current.errors);
    if (current && typeof current === 'object' && 'cause' in current && current.cause !== undefined)
      pending.push(current.cause);
  }
  const code = error instanceof Error && /^REVIEW_[A-Z_]+$/.test(error.message) ? error.message
    : error && typeof error === 'object' && 'code' in error
      && (typeof error.code === 'string' || typeof error.code === 'number') ? String(error.code)
      : error instanceof Error ? error.name : 'UNKNOWN_ERROR';
  const explanation = code === 'REVIEW_MODEL_NOT_ENABLED'
    ? 'The configured Reviewer model is absent from the current Copilot account enabled-model list; no inference was submitted for this check. Select an enabled Reviewer model or restore follow-business.'
    : code === 'REVIEW_MODEL_NOT_SUPPORTED'
      ? 'The configured Reviewer model is not in the supported Reviewer model list; no inference was submitted for this check. Select a verified Reviewer model, the current main model, or restore follow-business.'
      : code === 'REVIEW_AUTH_IDENTITY_MISMATCH'
      ? 'The authenticated business and Reviewer identities or GitHub hosts do not match.'
      : code === 'REVIEW_AUTH_IDENTITY_UNAVAILABLE'
        ? 'The authenticated identity/host could not be established for both runtimes.'
        : code === 'REVIEW_SOURCE_FILES_LOCKED' ? PUBLIC_FAILURES.REVIEW_SOURCE_FILES_LOCKED : undefined;
  return redactReviewError([
    `Stage: ${context.stage}`, `Error code: ${code}`,
    ...(context.businessModel ? [`Business model: ${context.businessModel}`] : []),
    ...(context.model ? [`Reviewer model: ${context.model}`] : []),
    ...(context.attemptId ? [`Attempt: ${context.attemptId}`] : []),
    ...(explanation ? [explanation] : []),
    messages.join('\nCaused by:\n'),
  ].join('\n'), context.privateValues);
}
