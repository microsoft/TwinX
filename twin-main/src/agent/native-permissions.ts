// Copyright (c) Microsoft Corporation.
// Licensed under the MIT License.

import { createHash } from 'node:crypto';
import type {
  CopilotSession,
  PermissionHandler,
  PermissionRequest,
  PermissionRequestedData,
  PermissionCompletedData,
} from '@microsoft/copilot-sdk';

type PermissionDecisionRequest = Parameters<CopilotSession['rpc']['permissions']['handlePendingPermissionRequest']>[0];
import { z } from 'zod';
import { redactDiagnosticText } from '../diagnostic-redaction.js';
import { getLogger } from '../log.js';

const log = getLogger('native-permissions');

export const NATIVE_PERMISSION_ACTION = 'nativePermissionDecision';
export const NATIVE_PERMISSION_RELAY_CAP = 'native-permission-cards-v1';
const CARD_BYTE_LIMIT = 24_000;
const RECENT_RESOLVED_TTL_MS = 5 * 60_000;
const STANDARD_PROMPT_KINDS = new Set(['commands', 'read', 'write', 'url', 'workflow']);

export function isExtensionAccessRequest(kind: unknown): boolean {
  return kind === 'extension-permission-access' || kind === 'extension-env-access';
}

export type NativePermissionDecisionKind = 'approve-once' | 'reject';
export type NativePermissionState = 'pending' | 'deciding' | 'approved' | 'denied' | 'cancelled' | 'expired';
export type NativePermissionSurface = 'console' | 'teams';

export interface NativePermissionSummary {
  kind: string;
  operation: string;
  target: string;
  executionIdentity: string;
  effectiveScope: string;
  managedApprovalRequired: boolean;
}

export interface NativePermissionView {
  botAppId: string;
  conversationId: string;
  isTestChat: boolean;
  sessionId: string;
  requestId: string;
  operationDigest: string;
  createdAt: string;
  state: NativePermissionState;
  summary: NativePermissionSummary;
  decidedBy?: {
    surface: NativePermissionSurface;
    principal: string;
    decidedAt: string;
  };
  teamsCardStatus?: 'not-applicable' | 'sent' | 'unavailable';
  outcomeMessage?: string;
}

export interface TeamsCardDeliveryRef {
  conversationId: string;
  messageId: string;
  chatThread?: { chatId: string; rootMessageId: string };
}

export interface NativePermissionTeamsTransport {
  sendCard: (input: {
    conversationId: string;
    card: Record<string, unknown>;
  }) => Promise<{ delivery?: TeamsCardDeliveryRef; unavailableReason?: string }>;
  updateCard: (input: {
    delivery: TeamsCardDeliveryRef;
    card: Record<string, unknown>;
  }) => Promise<void>;
}

export type NativePermissionRpcSubmit = (
  params: PermissionDecisionRequest,
) => Promise<{ success: boolean }>;

interface PendingNativePermissionRecord {
  botAppId: string;
  conversationId: string;
  isTestChat: boolean;
  sessionId: string;
  sessionEpoch: number;
  requestId: string;
  operationDigest: string;
  createdAt: string;
  state: NativePermissionState;
  summary: NativePermissionSummary;
  decidedBy?: {
    surface: NativePermissionSurface;
    principal: string;
    decidedAt: string;
  };
  teamsCard?: TeamsCardDeliveryRef;
  teamsCardStatus: 'not-applicable' | 'sent' | 'unavailable';
  outcomeMessage?: string;
  resolvedAtMs?: number;
  submitDecision: NativePermissionRpcSubmit;
  isSessionActive: () => boolean;
}

export interface RegisterPendingPermissionInput {
  conversationId: string;
  isTestChat: boolean;
  sessionId: string;
  sessionEpoch: number;
  event: Pick<PermissionRequestedData, 'requestId' | 'permissionRequest' | 'promptRequest' | 'permissionMode' | 'agentMode'>;
  executionIdentity: string;
  submitDecision: NativePermissionRpcSubmit;
  isSessionActive: () => boolean;
}

export interface SubmitNativePermissionDecisionInput {
  botAppId: string;
  conversationId: string;
  sessionId: string;
  requestId: string;
  operationDigest: string;
  decision: string;
  surface: NativePermissionSurface;
  principal: string;
  /** Required when surface === 'teams' to bind the click to the exact owner-private card message. */
  replyToId?: string;
  /** Optional conversation matcher (e.g. Teams personal-chat alias or thread parent). */
  matchesConversation?: (recordConversationId: string) => boolean;
}

export type NativePermissionDecisionOutcome =
  | { ok: true; state: 'approved' | 'denied'; view: NativePermissionView }
  | { ok: false; code: string; message: string; view?: NativePermissionView };

/**
 * Shared predicate matching #1458: returns true whenever managed settings still
 * require a human decision on this native permission request.
 */
export function isManagedHumanApprovalRequired(
  request: PermissionRequest,
  promptRequest?: { kind?: string; managedApprovalRequired?: boolean } | null,
): boolean {
  const promptRequirement = promptRequest && 'managedApprovalRequired' in promptRequest
    ? promptRequest.managedApprovalRequired
    : undefined;
  const canClearRawRequirement = !!promptRequest?.kind && STANDARD_PROMPT_KINDS.has(promptRequest.kind);
  const rawManaged = 'managedApprovalRequired' in request
    ? (request as { managedApprovalRequired?: boolean }).managedApprovalRequired
    : undefined;
  return promptRequirement === true
    || (rawManaged === true && (!canClearRawRequirement || promptRequirement !== false));
}

/**
 * Returns true when the permission request asks to run outside the OS sandbox
 * (either a detached command that cannot be sandboxed, or a retry after a
 * sandbox denial when `sandbox.allowBypass` is enabled). Never silently
 * auto-approve these requests.
 */
export function isSandboxBypassRequest(
  request: PermissionRequest,
  promptRequest?: { requestSandboxBypass?: boolean } | null,
): boolean {
  return (request as { requestSandboxBypass?: boolean }).requestSandboxBypass === true
    || promptRequest?.requestSandboxBypass === true;
}

/**
 * Evaluate a sandbox-bypass permission request. Returns null if the request is
 * not asking to bypass the sandbox; returns `{ kind: 'no-result' }` when
 * explicit owner approval is enabled and available; otherwise rejects.
 */
export function evaluateSandboxBypassDecision(
  request: PermissionRequest,
  promptRequest?: { requestSandboxBypass?: boolean } | null,
  options?: { allowHumanApproval?: boolean },
): { kind: 'no-result' } | { kind: 'reject'; feedback: string } | null {
  if (!isSandboxBypassRequest(request, promptRequest)) return null;
  if (options?.allowHumanApproval) {
    return { kind: 'no-result' };
  }
  return {
    kind: 'reject',
    feedback: 'Sandbox bypass is disabled by policy; operation must run inside the sandbox.',
  };
}

/**
 * Drop-in replacement for bare SDK `approveAll` when external-tool-gate is off.
 * Unlike SDK `approveAll` (which throws when managed settings are enabled and
 * causes the SDK to auto-reject with `user-not-available`), this handler returns
 * `{ kind: 'no-result' }` so the pending request remains open for human review.
 */
export function createManagedSafeApproveAllHandler(options?: {
  allowSandboxBypassApproval?: () => boolean;
}): PermissionHandler {
  return (request, invocation) => {
    const prompt = invocation?.promptRequest as
      { kind?: string; managedApprovalRequired?: boolean; requestSandboxBypass?: boolean } | undefined;
    const bypassDecision = evaluateSandboxBypassDecision(request, prompt, {
      allowHumanApproval: options?.allowSandboxBypassApproval?.(),
    });
    if (bypassDecision) {
      log.info('sandbox bypass permission handled (tool-gate off)', {
        sessionId: invocation?.sessionId,
        toolCallId: request.toolCallId,
        decision: bypassDecision.kind,
      });
      return bypassDecision;
    }
    if (isManagedHumanApprovalRequired(request, prompt)) {
      log.info('managed permission awaits human review (tool-gate off)', {
        sessionId: invocation?.sessionId,
        toolCallId: request.toolCallId,
      });
      return { kind: 'no-result' as const };
    }
    return { kind: 'approve-once' as const };
  };
}

function cleanText(raw: unknown, maxLen: number): string {
  if (typeof raw !== 'string') return '';
  const stripped = redactDiagnosticText(raw)
    .replace(/[\x00-\x08\x0b\x0c\x0e-\x1f\x7f]/g, ' ')
    .replace(/\s+/g, ' ')
    .trim();
  if (stripped.length <= maxLen) return stripped;
  return `${stripped.slice(0, Math.max(1, maxLen - 1))}…`;
}

function extractTarget(request: Record<string, unknown>, prompt: Record<string, unknown> | undefined): string {
  const parts: string[] = [];
  const push = (label: string, val: unknown, maxLen = 280) => {
    const text = cleanText(val, maxLen);
    if (text) parts.push(`${label}: ${text}`);
  };
  if (prompt) {
    if (typeof prompt.path === 'string') push('Path', prompt.path);
    if (typeof prompt.fileName === 'string') push('File', prompt.fileName);
    if (typeof prompt.url === 'string') push('URL', prompt.url);
    if (typeof prompt.fullCommandText === 'string') push('Command', prompt.fullCommandText, 320);
    else if (typeof prompt.command === 'string') push('Command', prompt.command, 320);
    if (typeof prompt.serverName === 'string' || typeof prompt.toolName === 'string') {
      const mcp = [prompt.serverName, prompt.toolName].filter(v => typeof v === 'string' && v.trim()).join(' / ');
      if (mcp) push('Tool', mcp);
    }
    if (Array.isArray(prompt.possiblePaths) && prompt.possiblePaths.length > 0) {
      const joined = prompt.possiblePaths.filter((p): p is string => typeof p === 'string').slice(0, 4).join(', ');
      if (joined) push('Paths', joined, 260);
    }
    if (Array.isArray(prompt.possibleUrls) && prompt.possibleUrls.length > 0) {
      const joined = prompt.possibleUrls.filter((u): u is string => typeof u === 'string').slice(0, 4).join(', ');
      if (joined) push('URLs', joined, 260);
    }
  }
  if (parts.length === 0) {
    if (typeof request.path === 'string') push('Path', request.path);
    if (typeof request.fileName === 'string') push('File', request.fileName);
    if (typeof request.url === 'string') push('URL', request.url);
    if (typeof request.fullCommandText === 'string') push('Command', request.fullCommandText, 320);
    if (typeof request.serverName === 'string' || typeof request.toolName === 'string') {
      const mcp = [request.serverName, request.toolName].filter(v => typeof v === 'string' && v.trim()).join(' / ');
      if (mcp) push('Tool', mcp);
    }
    if (typeof request.intention === 'string') push('Intent', request.intention, 240);
  }
  if (parts.length === 0) return '(unspecified target)';
  return cleanText(parts.join(' | '), 500);
}

export function summarizePermissionRequest(
  event: Pick<PermissionRequestedData, 'permissionRequest' | 'promptRequest' | 'permissionMode' | 'agentMode'>,
  executionIdentity: string,
): NativePermissionSummary {
  const req = (event.permissionRequest ?? {}) as unknown as Record<string, unknown>;
  const prompt = (event.promptRequest ?? undefined) as unknown as Record<string, unknown> | undefined;
  const kind = cleanText(prompt?.kind ?? req.kind ?? 'tool', 48) || 'tool';
  const rawOperation =
    (typeof prompt?.title === 'string' && prompt.title)
    || (typeof prompt?.intention === 'string' && prompt.intention)
    || (typeof req.intention === 'string' && req.intention)
    || (typeof req.toolName === 'string' && `Run ${req.toolName}`)
    || `Execute ${kind} operation`;
  const operation = cleanText(rawOperation, 160) || `Execute ${kind} operation`;
  const target = extractTarget(req, prompt);
  const identity = cleanText(executionIdentity || 'Owner session', 120) || 'Owner session';
  const modeBits = [
    event.permissionMode ? `permission mode: ${cleanText(event.permissionMode, 32)}` : '',
    event.agentMode ? `agent mode: ${cleanText(event.agentMode, 32)}` : '',
  ].filter(Boolean);
  const sandboxBypass = isSandboxBypassRequest(
    event.permissionRequest,
    event.promptRequest as { requestSandboxBypass?: boolean } | undefined,
  );
  const scopeBase = sandboxBypass
    ? 'One-time unsandboxed execution (sandbox bypass) in this session'
    : 'One-time execution in this session';
  const effectiveScope = modeBits.length > 0
    ? `${scopeBase} (${modeBits.join(', ')})`
    : scopeBase;
  const managedApprovalRequired = isManagedHumanApprovalRequired(
    event.permissionRequest,
    event.promptRequest as { kind?: string; managedApprovalRequired?: boolean } | undefined,
  );
  return {
    kind,
    operation,
    target,
    executionIdentity: identity,
    effectiveScope,
    managedApprovalRequired,
  };
}

export function computeOperationDigest(input: {
  botAppId: string;
  conversationId: string;
  sessionId: string;
  requestId: string;
  summary: NativePermissionSummary;
}): string {
  const canonical = JSON.stringify({
    botAppId: input.botAppId.toLowerCase(),
    conversationId: input.conversationId,
    sessionId: input.sessionId,
    requestId: input.requestId,
    kind: input.summary.kind,
    operation: input.summary.operation,
    target: input.summary.target,
    executionIdentity: input.summary.executionIdentity,
    effectiveScope: input.summary.effectiveScope,
  });
  return createHash('sha256').update(canonical).digest('hex').slice(0, 32);
}

const cardActionSchema = z.object({
  action: z.literal(NATIVE_PERMISSION_ACTION),
  botAppId: z.string().trim().min(1).max(128),
  conversationId: z.string().trim().min(1).max(2048),
  sessionId: z.string().trim().min(1).max(256),
  requestId: z.string().trim().min(1).max(256),
  digest: z.string().regex(/^[0-9a-f]{32}$/),
  decision: z.enum(['approve-once', 'reject']),
}).strict();

export type ParsedNativePermissionCardAction = z.infer<typeof cardActionSchema>;

export function isNativePermissionCardAction(value: unknown): boolean {
  return !!value && typeof value === 'object' && !Array.isArray(value)
    && 'action' in value && (value as { action?: unknown }).action === NATIVE_PERMISSION_ACTION;
}

export function parseNativePermissionCardAction(value: unknown): ParsedNativePermissionCardAction | null {
  if (!isNativePermissionCardAction(value)) return null;
  const parsed = cardActionSchema.safeParse(value);
  return parsed.success ? parsed.data : null;
}

const plain = (value: string) => value.replace(/([\\`*_[\]<>#|~-])/g, '\\$1');

export function nativePermissionCard(view: NativePermissionView): Record<string, unknown> {
  const statusHeading: Record<NativePermissionState, string> = {
    pending: 'Permission approval required (Owner only)',
    deciding: 'Permission decision in progress…',
    approved: 'Permission approved (once)',
    denied: 'Permission denied',
    cancelled: 'Permission request cancelled',
    expired: 'Permission request expired',
  };
  const render = (targetMax: number): Record<string, unknown> => {
    const targetText = view.summary.target.length <= targetMax
      ? view.summary.target
      : `${view.summary.target.slice(0, Math.max(1, targetMax - 1))}…`;
    const facts = [
      { title: 'Operation', value: plain(view.summary.operation) },
      { title: 'Target', value: plain(targetText) },
      { title: 'Identity', value: plain(view.summary.executionIdentity) },
      { title: 'Scope', value: plain(view.summary.effectiveScope) },
      { title: 'Request', value: plain(view.requestId.slice(0, 36)) },
    ];
    if (view.decidedBy) {
      facts.push({
        title: 'Decided',
        value: plain(`${view.state} via ${view.decidedBy.surface} (${view.decidedBy.principal})`),
      });
    }
    const card: Record<string, unknown> = {
      type: 'AdaptiveCard',
      $schema: 'http://adaptivecards.io/schemas/adaptive-card.json',
      version: '1.4',
      body: [
        {
          type: 'TextBlock',
          text: plain(statusHeading[view.state]),
          weight: 'Bolder',
          size: 'Medium',
          wrap: true,
        },
        ...(view.outcomeMessage ? [{
          type: 'TextBlock',
          text: plain(view.outcomeMessage),
          isSubtle: true,
          wrap: true,
        }] : []),
        {
          type: 'FactSet',
          facts,
        },
        ...(view.state === 'pending' ? [{
          type: 'TextBlock',
          text: 'Only you can see this card. Choosing Allow once permits only this single operation.',
          isSubtle: true,
          size: 'Small',
          wrap: true,
        }] : []),
      ],
    };
    if (view.state === 'pending') {
      const payloadBase = {
        action: NATIVE_PERMISSION_ACTION,
        botAppId: view.botAppId,
        conversationId: view.conversationId,
        sessionId: view.sessionId,
        requestId: view.requestId,
        digest: view.operationDigest,
      };
      card.actions = [
        {
          type: 'Action.Submit',
          title: 'Allow once',
          style: 'positive',
          associatedInputs: 'none',
          data: { ...payloadBase, decision: 'approve-once' },
        },
        {
          type: 'Action.Submit',
          title: 'Deny',
          style: 'destructive',
          associatedInputs: 'none',
          data: { ...payloadBase, decision: 'reject' },
        },
      ];
    }
    return card;
  };
  let card = render(500);
  if (Buffer.byteLength(JSON.stringify(card), 'utf8') > CARD_BYTE_LIMIT) {
    card = render(160);
  }
  return card;
}

function recordKey(conversationId: string, sessionId: string, requestId: string): string {
  return `${conversationId}\u0000${sessionId}\u0000${requestId}`;
}

export class NativePermissionManager {
  private readonly records = new Map<string, PendingNativePermissionRecord>();

  constructor(private readonly opts: {
    botAppId: string;
    ownerAadId: string;
    teams?: NativePermissionTeamsTransport;
    onChanged?: (conversationId: string, views: NativePermissionView[]) => void;
    resolveConversationId?: (conversationId: string) => string;
    now?: () => number;
  }) {}

  private now(): number {
    return this.opts.now ? this.opts.now() : Date.now();
  }

  private toView(rec: PendingNativePermissionRecord): NativePermissionView {
    return {
      botAppId: rec.botAppId,
      conversationId: rec.conversationId,
      isTestChat: rec.isTestChat,
      sessionId: rec.sessionId,
      requestId: rec.requestId,
      operationDigest: rec.operationDigest,
      createdAt: rec.createdAt,
      state: rec.state,
      summary: { ...rec.summary },
      ...(rec.decidedBy ? { decidedBy: { ...rec.decidedBy } } : {}),
      teamsCardStatus: rec.teamsCardStatus,
      ...(rec.outcomeMessage ? { outcomeMessage: rec.outcomeMessage } : {}),
    };
  }

  private pruneExpired(): void {
    const cutoff = this.now() - RECENT_RESOLVED_TTL_MS;
    for (const [key, rec] of this.records) {
      if (rec.state !== 'pending' && rec.state !== 'deciding' && rec.resolvedAtMs !== undefined && rec.resolvedAtMs < cutoff) {
        this.records.delete(key);
      }
    }
  }

  private emitChanged(conversationId: string): void {
    this.opts.onChanged?.(conversationId, this.listForConversation(conversationId));
  }

  listForConversation(conversationId: string): NativePermissionView[] {
    this.pruneExpired();
    const resolvedId = this.opts.resolveConversationId?.(conversationId) ?? conversationId;
    const out: NativePermissionView[] = [];
    for (const rec of this.records.values()) {
      if (rec.conversationId === conversationId || rec.conversationId === resolvedId) out.push(this.toView(rec));
    }
    return out.sort((a, b) => a.createdAt.localeCompare(b.createdAt));
  }

  async registerPending(input: RegisterPendingPermissionInput): Promise<NativePermissionView> {
    this.pruneExpired();
    const requestId = input.event.requestId?.trim();
    if (!requestId) throw new Error('Missing permission requestId');
    const key = recordKey(input.conversationId, input.sessionId, requestId);
    const existing = this.records.get(key);
    if (existing) {
      return this.toView(existing);
    }

    const summary = summarizePermissionRequest(input.event, input.executionIdentity);
    const operationDigest = computeOperationDigest({
      botAppId: this.opts.botAppId,
      conversationId: input.conversationId,
      sessionId: input.sessionId,
      requestId,
      summary,
    });
    const record: PendingNativePermissionRecord = {
      botAppId: this.opts.botAppId,
      conversationId: input.conversationId,
      isTestChat: input.isTestChat,
      sessionId: input.sessionId,
      sessionEpoch: input.sessionEpoch,
      requestId,
      operationDigest,
      createdAt: new Date(this.now()).toISOString(),
      state: 'pending',
      summary,
      teamsCardStatus: input.isTestChat ? 'not-applicable' : 'unavailable',
      submitDecision: input.submitDecision,
      isSessionActive: input.isSessionActive,
    };
    this.records.set(key, record);

    log.info('native permission request registered', {
      botAppId: this.opts.botAppId,
      conversationId: input.conversationId,
      isTestChat: input.isTestChat,
      sessionId: input.sessionId,
      requestId,
      kind: summary.kind,
      operationDigest,
      managedApprovalRequired: summary.managedApprovalRequired,
    });

    this.emitChanged(input.conversationId);

    if (!input.isTestChat && this.opts.teams) {
      try {
        const card = nativePermissionCard(this.toView(record));
        const sent = await this.opts.teams.sendCard({
          conversationId: input.conversationId,
          card,
        });
        if (sent.delivery) {
          record.teamsCard = sent.delivery;
          record.teamsCardStatus = 'sent';
          log.info('owner-private permission card delivered', {
            conversationId: input.conversationId,
            sessionId: input.sessionId,
            requestId,
            messageId: sent.delivery.messageId,
          });
          // If the request already settled while the Teams card POST was in flight,
          // immediately update the card to remove buttons and show the final state.
          if (record.state !== 'pending') {
            await this.updateTeamsCardBestEffort(record);
          }
        } else {
          record.teamsCardStatus = 'unavailable';
          log.warn('owner-private permission card unavailable; Console remains active', {
            conversationId: input.conversationId,
            sessionId: input.sessionId,
            requestId,
            reason: sent.unavailableReason ?? 'unavailable',
          });
        }
      } catch (err) {
        record.teamsCardStatus = 'unavailable';
        log.warn('owner-private permission card send failed; Console remains active', {
          conversationId: input.conversationId,
          sessionId: input.sessionId,
          requestId,
          error: err instanceof Error ? err.message : String(err),
        });
      }
      this.emitChanged(input.conversationId);
    }

    return this.toView(record);
  }

  async submitDecision(input: SubmitNativePermissionDecisionInput): Promise<NativePermissionDecisionOutcome> {
    this.pruneExpired();
    if (input.decision !== 'approve-once' && input.decision !== 'reject') {
      log.warn('native permission decision rejected: unsupported decision kind', {
        conversationId: input.conversationId,
        sessionId: input.sessionId,
        requestId: input.requestId,
        surface: input.surface,
      });
      return {
        ok: false,
        code: 'INVALID_DECISION',
        message: 'Only one-time allow (approve-once) or deny (reject) is supported.',
      };
    }
    if (input.botAppId.toLowerCase() !== this.opts.botAppId.toLowerCase()) {
      log.warn('native permission decision rejected: bot mismatch', {
        expectedBot: this.opts.botAppId,
        actualBot: input.botAppId,
        requestId: input.requestId,
        surface: input.surface,
      });
      return { ok: false, code: 'BOT_MISMATCH', message: 'Permission request belongs to a different bot.' };
    }

    const resolvedConversationId = this.opts.resolveConversationId?.(input.conversationId) ?? input.conversationId;
    let record = this.records.get(recordKey(input.conversationId, input.sessionId, input.requestId));
    if (!record && resolvedConversationId !== input.conversationId) {
      record = this.records.get(recordKey(resolvedConversationId, input.sessionId, input.requestId));
    }
    if (!record && input.matchesConversation) {
      for (const candidate of this.records.values()) {
        if (candidate.sessionId === input.sessionId
          && candidate.requestId === input.requestId
          && input.matchesConversation(candidate.conversationId)) {
          record = candidate;
          break;
        }
      }
    }
    if (!record) {
      log.info('native permission decision rejected: unknown or stale request', {
        conversationId: input.conversationId,
        sessionId: input.sessionId,
        requestId: input.requestId,
        surface: input.surface,
      });
      return { ok: false, code: 'NOT_FOUND', message: 'Pending permission request was not found or has expired.' };
    }
    if (input.matchesConversation && !input.matchesConversation(record.conversationId)) {
      log.warn('native permission decision rejected: authenticated conversation mismatch', {
        payloadConversationId: input.conversationId,
        recordConversationId: record.conversationId,
        sessionId: record.sessionId,
        requestId: record.requestId,
        surface: input.surface,
      });
      return {
        ok: false,
        code: 'CONVERSATION_MISMATCH',
        message: 'Permission request belongs to a different conversation.',
      };
    }
    if (record.operationDigest !== input.operationDigest) {
      log.warn('native permission decision rejected: operation digest mismatch', {
        conversationId: record.conversationId,
        sessionId: record.sessionId,
        requestId: record.requestId,
        surface: input.surface,
      });
      return {
        ok: false,
        code: 'DIGEST_MISMATCH',
        message: 'Operation details no longer match the pending request.',
        view: this.toView(record),
      };
    }
    if (input.surface === 'teams') {
      if (!record.teamsCard || !input.replyToId || input.replyToId.trim() !== record.teamsCard.messageId) {
        log.warn('native permission Teams card decision rejected: card message mismatch', {
          conversationId: record.conversationId,
          sessionId: record.sessionId,
          requestId: record.requestId,
          hasCard: !!record.teamsCard,
        });
        return {
          ok: false,
          code: 'CARD_MISMATCH',
          message: 'Card action does not match the active owner-private permission card.',
          view: this.toView(record),
        };
      }
    }
    if (record.state !== 'pending') {
      log.info('native permission decision rejected: already decided or closed', {
        conversationId: record.conversationId,
        sessionId: record.sessionId,
        requestId: record.requestId,
        state: record.state,
        surface: input.surface,
      });
      return {
        ok: false,
        code: 'ALREADY_DECIDED',
        message: `Permission request is already ${record.state}.`,
        view: this.toView(record),
      };
    }
    if (!record.isSessionActive()) {
      record.state = 'expired';
      record.outcomeMessage = 'Session is no longer active; operation was not approved.';
      record.resolvedAtMs = this.now();
      await this.updateTeamsCardBestEffort(record);
      this.emitChanged(record.conversationId);
      return {
        ok: false,
        code: 'SESSION_INACTIVE',
        message: 'The owning session is no longer active.',
        view: this.toView(record),
      };
    }

    // Single-winner lock before awaiting SDK RPC.
    record.state = 'deciding';
    this.emitChanged(record.conversationId);

    const decision: NativePermissionDecisionKind = input.decision;
    const rpcParams: PermissionDecisionRequest = {
      requestId: record.requestId,
      result: decision === 'approve-once'
        ? { kind: 'approve-once' }
        : { kind: 'reject', feedback: 'Denied by owner.' },
      decisionContext: {
        outcome: 'prompted_user',
        source: 'human_response',
        surface: 'sdk',
        responseCapability: 'interactive',
      },
    };

    try {
      const rpcResult = await record.submitDecision(rpcParams);
      // Fail closed unless SDK explicitly reports `{ success: true }`.
      const applied = !!rpcResult && typeof rpcResult === 'object'
        && (rpcResult as { success?: unknown }).success === true;
      if (!applied) {
        if (record.state === 'deciding') {
          record.state = 'expired';
          record.outcomeMessage = 'Request was already resolved before this decision arrived.';
          record.resolvedAtMs = this.now();
        }
        log.info('native permission decision not applied by SDK (already resolved)', {
          botAppId: record.botAppId,
          conversationId: record.conversationId,
          sessionId: record.sessionId,
          requestId: record.requestId,
          surface: input.surface,
          principal: input.principal,
          decision,
        });
        await this.updateTeamsCardBestEffort(record);
        this.emitChanged(record.conversationId);
        return {
          ok: false,
          code: 'ALREADY_RESOLVED',
          message: 'The permission request was already resolved.',
          view: this.toView(record),
        };
      }

      const finalState: 'approved' | 'denied' = decision === 'approve-once' ? 'approved' : 'denied';
      record.state = finalState;
      record.decidedBy = {
        surface: input.surface,
        principal: input.principal,
        decidedAt: new Date(this.now()).toISOString(),
      };
      record.outcomeMessage = finalState === 'approved'
        ? 'Approved once by owner.'
        : 'Denied by owner; operation was not executed.';
      record.resolvedAtMs = this.now();

      log.info('native permission decision applied', {
        botAppId: record.botAppId,
        conversationId: record.conversationId,
        sessionId: record.sessionId,
        requestId: record.requestId,
        operationDigest: record.operationDigest,
        surface: input.surface,
        principal: input.principal,
        decision,
        finalState,
      });

      await this.updateTeamsCardBestEffort(record);
      this.emitChanged(record.conversationId);
      return { ok: true, state: finalState, view: this.toView(record) };
    } catch (err) {
      const msg = err instanceof Error ? err.message : String(err);
      if (record.state === 'deciding') {
        record.state = 'expired';
        record.outcomeMessage = `Decision could not be delivered (${cleanText(msg, 120)}).`;
        record.resolvedAtMs = this.now();
      }
      log.warn('native permission decision RPC failed', {
        botAppId: record.botAppId,
        conversationId: record.conversationId,
        sessionId: record.sessionId,
        requestId: record.requestId,
        surface: input.surface,
        decision,
        error: msg,
      });
      await this.updateTeamsCardBestEffort(record);
      this.emitChanged(record.conversationId);
      return {
        ok: false,
        code: 'RPC_FAILED',
        message: 'Could not deliver decision to Copilot session; request was not approved.',
        view: this.toView(record),
      };
    }
  }

  async completeFromSdk(
    conversationId: string,
    sessionId: string,
    event: Pick<PermissionCompletedData, 'requestId' | 'result' | 'decisionSource'>,
  ): Promise<void> {
    const requestId = event.requestId?.trim();
    if (!requestId) return;
    const record = this.records.get(recordKey(conversationId, sessionId, requestId));
    if (!record) return;
    if (record.state === 'approved' || record.state === 'denied' || record.state === 'cancelled' || record.state === 'expired') {
      return;
    }

    const resultKind = (event.result as { kind?: string } | undefined)?.kind ?? '';
    if (resultKind === 'approved' || resultKind === 'approve-once' || resultKind === 'approved-for-session' || resultKind === 'approved-for-location') {
      record.state = 'approved';
      record.outcomeMessage = record.outcomeMessage ?? 'Completed (approved).';
    } else if (resultKind === 'cancelled') {
      record.state = 'cancelled';
      record.outcomeMessage = 'Cancelled before approval.';
    } else {
      record.state = 'denied';
      record.outcomeMessage = record.outcomeMessage ?? `Completed (${cleanText(resultKind || 'denied', 48)}).`;
    }
    record.resolvedAtMs = this.now();

    log.info('native permission completed via SDK event', {
      conversationId,
      sessionId,
      requestId,
      resultKind,
      decisionSource: event.decisionSource ?? 'unknown',
      state: record.state,
    });

    await this.updateTeamsCardBestEffort(record);
    this.emitChanged(conversationId);
  }

  pendingCount(): number {
    let count = 0;
    for (const rec of this.records.values()) {
      if (rec.state === 'pending' && !rec.isTestChat && rec.isSessionActive()) count++;
    }
    return count;
  }

  hasPendingForConversation(conversationId: string): boolean {
    for (const rec of this.records.values()) {
      if (rec.conversationId !== conversationId) continue;
      if (rec.state === 'pending' || rec.state === 'deciding') return true;
    }
    return false;
  }

  async clearSession(conversationId: string, sessionId?: string, reason = 'Session ended before a decision was made.'): Promise<void> {
    const updated: PendingNativePermissionRecord[] = [];
    for (const rec of this.records.values()) {
      if (rec.conversationId !== conversationId) continue;
      if (sessionId && rec.sessionId !== sessionId) continue;
      if (rec.state === 'pending' || rec.state === 'deciding') {
        rec.state = 'cancelled';
        rec.outcomeMessage = reason;
        rec.resolvedAtMs = this.now();
        updated.push(rec);
      }
    }
    if (updated.length === 0) return;
    await Promise.allSettled(updated.map(rec => this.updateTeamsCardBestEffort(rec)));
    this.emitChanged(conversationId);
  }

  private async updateTeamsCardBestEffort(record: PendingNativePermissionRecord): Promise<void> {
    if (!record.teamsCard || !this.opts.teams) return;
    try {
      await this.opts.teams.updateCard({
        delivery: record.teamsCard,
        card: nativePermissionCard(this.toView(record)),
      });
    } catch (err) {
      log.warn('owner-private permission card update failed', {
        conversationId: record.conversationId,
        requestId: record.requestId,
        messageId: record.teamsCard.messageId,
        error: err instanceof Error ? err.message : String(err),
      });
    }
  }
}
