// Copyright (c) Microsoft Corporation.
// Licensed under the MIT License.

import './env/copilot-launcher.js';
import express from 'express';
import { createHash, randomUUID } from 'node:crypto';
import { appendFileSync, mkdirSync, readFileSync, renameSync, statSync, writeFileSync } from 'node:fs';
import { join, resolve } from 'node:path';
import { ToolSet, type CopilotClient, type CopilotSession, type CreateSessionOptions, type SessionEvent } from '@microsoft/copilot-sdk';
import { z } from 'zod';
import { configureRepoDataDir } from './config.js';
import { configureLogDir, getLogger } from './log.js';
import { openDb, migrate } from './db.js';
import { Orchestrator } from './agent/orchestrator.js';
import { ConversationWorker } from './agent/worker.js';
import { handleActivity } from './server.js';
import type { MessageOutput } from './message-output.js';
import type { ActivityPayload } from './relay-client.js';
import type { PeerMessageEvent } from '../../protocol/peer.js';
import { ConversationsRepo } from './repo/conversations.js';
import { SessionsRepo } from './repo/sessions.js';
import { EventsRepo } from './repo/events.js';
import { ReplyResultsRepo } from './repo/reply-results.js';
import { PendingEventsRepo } from './repo/pending-events.js';
import { BotMessagesRepo } from './repo/bot-messages.js';
import { ConversationMembersRepo } from './repo/conversation-members.js';
import { GlobalUsersRepo } from './repo/global-users.js';
import { MainAgentOverridesRepo } from './repo/main-agent-overrides.js';
import { SchedulesRepo } from './schedule/repo.js';
import { findPackageRoot } from './agent/sdk-manager.js';
import { resolveNativeTranscriptPath } from './web/native-transcript.js';
import { createLocalCopilot, configureLocalSession, canonicalLocalCallableTools, localGitHubToken, localCopilotIdentity, localSessionConfig, LOCAL_CUSTOM_TOOLS } from './local-session.js';
import { promptPartOverrideSchema, type PromptPartOverride } from './agent-files/index.js';
import { assertLocalDiskSpace } from './local-disk.js';

const log = getLogger('local-run');
export const ownerContextSchema = z.enum(['on', 'off']);
const OWNER = '11111111-1111-4111-8111-111111111111';
const ACTORS = {
  owner: { id: '29:local-owner', aadObjectId: OWNER, name: 'Local owner' },
  'non-owner': { id: '29:local-colleague', aadObjectId: '22222222-2222-4222-8222-222222222222', name: 'Local colleague' },
};
const BOT = '33333333-3333-4333-8333-333333333333';
export const LOCAL_CONVERSATION = '19:local-eval@thread.v2';
export const LOCAL_DEFAULT_IDENTITY = Object.freeze({
  botId: BOT, displayName: 'Twin',
  owner: Object.freeze({ aadId: OWNER, name: ACTORS.owner.name, upn: 'owner@example.invalid' }),
  contextPrompt: '',
});
const localActorSchema = z.object({
  id: z.string().min(1).max(256).refine(id => !id.toLowerCase().startsWith('28:')),
  aadObjectId: z.string().uuid().toLowerCase(),
  name: z.string().min(1).max(80),
}).strict();
export type LocalActorConfiguration = {
  owner: z.infer<typeof localActorSchema>;
  'non-owner': z.infer<typeof localActorSchema>;
};
export function resolveLocalActors(identity: { owner: { aadId: string; name: string } },
  configured?: LocalActorConfiguration): LocalActorConfiguration {
  const actors = z.object({ owner: localActorSchema, 'non-owner': localActorSchema }).strict().parse(configured ?? {
    owner: { ...ACTORS.owner, aadObjectId: identity.owner.aadId, name: identity.owner.name },
    'non-owner': { ...ACTORS['non-owner'],
      aadObjectId: identity.owner.aadId === ACTORS['non-owner'].aadObjectId ? OWNER : ACTORS['non-owner'].aadObjectId },
  });
  if (actors.owner.aadObjectId !== identity.owner.aadId || actors.owner.name !== identity.owner.name) {
    throw new Error('Local actor Owner must match the configured Owner');
  }
  const aliases = (actor: LocalActorConfiguration['owner']) => [actor.id, actor.aadObjectId, `29:${actor.aadObjectId}`];
  if (aliases(actors.owner).some(id => aliases(actors['non-owner']).includes(id))) {
    throw new Error('Local human actors must have distinct authenticated addresses');
  }
  return Object.freeze({ owner: Object.freeze(actors.owner), 'non-owner': Object.freeze(actors['non-owner']) });
}
const peerIdentitySchema = z.object({
  botId: z.string().uuid().toLowerCase(),
  displayName: z.string().regex(/^[a-zA-Z0-9][a-zA-Z0-9 ._-]{0,79}$/),
}).strict();
export const localIdentitySchema = peerIdentitySchema.extend({
  owner: z.object({
    aadId: z.string().uuid().toLowerCase(), name: z.string().min(1).max(80), upn: z.string().email(),
  }).strict(),
  contextPrompt: z.string().max(16_000).default(''),
});
export const localParticipantSchema = localIdentitySchema.extend({
  peers: z.array(peerIdentitySchema).max(7),
}).superRefine((participant, ctx) => {
  const ids = [participant.botId, ...participant.peers.map(peer => peer.botId)];
  if (new Set(ids).size !== ids.length) ctx.addIssue({ code: 'custom', message: 'Peer identities must be unique and exclude self' });
});
const humanTriggerSchema = z.object({
  text: z.string().trim().min(1).max(32_000),
  actor: z.enum(['owner', 'non-owner']).default('owner'),
}).strict();
export const localPeerTriggerSchema = z.object({
  actor: z.literal('peer'), text: z.string().min(1).max(32_000),
  senderBotId: z.string().uuid().toLowerCase(),
  messageId: z.string().min(1).max(256), contextId: z.string().min(1).max(256),
  replyTo: z.string().min(1).max(256).optional(),
}).strict();
const triggerSchema = z.union([humanTriggerSchema, localPeerTriggerSchema]);

interface LocalOutput {
  seq: number;
  turnId: string;
  messageId: string;
  operation: 'send' | 'update' | 'delete';
  text?: string;
  payload: unknown;
  candidateId?: string;
  publicationReceipt?: Record<string, unknown>;
}

export interface LocalReviewInput {
  candidateId: string;
  activity: Record<string, unknown>;
  host: { ownerAadId: string; botId: string; conversationId: string; source: string; actorAadId?: string; senderBotId?: string };
  session: CopilotSession;
  workspace: string;
  home: string;
  revision: number;
  frozenAt: number;
  expectedLogin?: string;
  sourceHistory?: {
    sourceSessionId: string;
    sourceRevision: number;
    events: SessionEvent[];
  };
  authorizationContext?: {
    sourceSessionId: string;
    sourceRevision: number;
    observedAt: string;
    inputs: Array<(ActivityPayload | PeerMessageEvent) & { authorizationTicket?: string }>;
    publicationClockBefore?: number;
    publicationClockAfter?: number;
    configuredOwnerContext?: {
      id: string; kind: 'owner_context'; actorId: string; text: string;
      ownerId: string; botId: string; conversationId: string; businessSessionId: string;
    };
  };
  businessContext?: {
    sourceKind: 'local-business-session-configuration';
    ownerAadId: string;
    botId: string;
    conversationId: string;
    sessionId: string;
    sourceRevision: number;
    systemMessage: { mode: 'append' | 'replace'; content: string };
  };
  /** Parent-selected minimum source fragments, frozen before publication FIFO. */
  publicationContext?: LocalPublicationContext;
  isCurrent(): boolean;
}
export interface LocalPublicationVisibility {
  conversationId: string;
  kind: 'bot_directed' | 'owner_facing' | 'conversation';
  audience: Array<{ participantId: string; role: 'bot' | 'owner' } | { actorId: string; role: 'human' }>;
}
export interface LocalPublicationContext {
  binding: Record<string, unknown> & { candidateId: string; bindingHash: string;
    visibility: LocalPublicationVisibility };
  sourceAuthorizationEvidence: Array<{
    participantId: string; ownerAadId: string; botId: string; ref: string; version: number;
    span: { start: number; end: number; raw: string }; spanHash: string;
    provenance: 'eval_owner_configuration';
  }>;
  visibility: LocalPublicationVisibility;
}
export interface LocalHostPublicationDenial {
  code: 'GRANT_POLICY_DENIED';
  classification: 'hostcheck_unknown';
  phase: 'capture' | 'commit';
  reason: 'authenticated_source_scope_not_established';
  source: { participantId: string; currentOwnerId: string; botId: string; authoritySequence: number;
    ref: string; version: number; spanHash: string };
}
export interface LocalReviewDecision {
  allow: boolean;
  code: string;
  attemptId: string;
  technicalError?: boolean;
  proofRequired?: boolean;
  expiresAt?: number;
  publicationDeadline?: number;
}

interface LocalTurn {
  id: string;
  text: string;
  actor: keyof typeof ACTORS | 'peer';
  senderBotId?: string;
  status: 'running' | 'completed' | 'silent' | 'failed' | 'timeout' | 'canceled';
  captureComplete: boolean;
  startedAt: string;
  completedAt?: string;
  sessionId?: string;
  nativeTranscript?: string;
  outputs: LocalOutput[];
  errors: string[];
}

export interface LocalRunOptions {
  data: string;
  port?: number;
  model?: string;
  timeoutMs?: number;
  participant?: z.input<typeof localParticipantSchema>;
  /** Static HOST-controlled human addresses; never accepted from trigger/model text. */
  actors?: LocalActorConfiguration;
  promptPart?: PromptPartOverride;
  ownerContext?: z.infer<typeof ownerContextSchema>;
  diskEstimateBytes?: number;
  /** In-process test seam; never exposed through HTTP. */
  createSession?: (config: CreateSessionOptions) => Promise<CopilotSession>;
  /** Evaluation-only final publication adapter; never exposed through HTTP. */
  reviewOutput?: {
    config?: unknown;
    requiresPublicationCoordinator?: boolean;
    requiresPublicationDeadline?: boolean;
    captureSourceHistory?: boolean;
    captureAuthorizationContext?: boolean;
    captureConfiguredOwnerContext?: boolean;
    observeAuthorizationAdmission?(input: {
      id: string; actor: { kind: 'owner' | 'non-owner' | 'peer'; id: string }; text: string;
      acceptedForBusiness: boolean; ownerAadId: string; botId: string; conversationId: string;
      sourceRevision: number; authorizationTicket?: string;
    }): void;
    observeAuthorizationHost?(input: {
      reason: string; sourceRevision: number; sourceSessionId?: string;
    }): void;
    observeAuthorizationSourceEvent?(event: SessionEvent): void;
    initializeSource?(input: Pick<LocalReviewInput, 'session' | 'workspace' | 'home' | 'expectedLogin'>
      & { host: Pick<LocalReviewInput['host'], 'ownerAadId' | 'botId' | 'conversationId'>;
        publicationClock?: () => number; publicationDeadlineRequired?: boolean }): Promise<void>;
    check(input: LocalReviewInput): Promise<LocalReviewDecision>;
    validatePublication?(input: LocalReviewInput, decision: LocalReviewDecision): LocalReviewDecision;
    close(): Promise<void>;
  };
  maxBusinessSubmissions?: number;
  /** Private LOCAL EVAL IPC adapter. Never an HTTP/model capability. */
  publicationCoordinator?: {
    defaultIdentity?: { botId: string; ownerAadId: string };
    actorConfiguration?: LocalActorConfiguration;
    publicationDeadlineRequired?: boolean;
    timeoutMs: number;
    clock(): number;
    validate?(candidateId: string, bindingHash: string): Promise<unknown>;
    validateAdmission(ticket: string, input: unknown): void;
    lifecycle(state: { runId: string; turnId: string; sessionId: string; revision: number;
      eligible: boolean; reason: string }): void;
    capture(input: { candidateId: string; activity: Record<string, unknown>;
      turnId: string; sessionId: string; revision: number; frozenHostAt: number; deadline: number }): Promise<{
        snapshot: LocalPublicationContext['binding'];
        publicationContext?: LocalPublicationContext;
        hostDenial?: LocalHostPublicationDenial;
      }>;
    commit(input: { candidateId: string; bindingHash: string; activity: Record<string, unknown>;
      turnId: string; sessionId: string; revision: number; publicationDeadline?: number }): Promise<Record<string, unknown>>;
  };
}

export async function startLocalRun(options: LocalRunOptions) {
  const wallStarted = performance.now();
  const ownerContext = ownerContextSchema.parse(options.ownerContext ?? 'on');
  const promptPart = options.promptPart ? promptPartOverrideSchema.parse(options.promptPart) : undefined;
  const promptPartInfo = promptPart
    ? { name: promptPart.name, sha256: createHash('sha256').update(promptPart.raw).digest('hex') }
    : null;
  const participant = options.participant ? localParticipantSchema.parse(options.participant) : undefined;
  const coordinated = options.publicationCoordinator;
  if (options.reviewOutput?.requiresPublicationCoordinator && !coordinated?.validate) {
    throw new Error('This review adapter requires private HOST publication coordination');
  }
  if (options.reviewOutput?.requiresPublicationDeadline && coordinated?.publicationDeadlineRequired !== true) {
    throw new Error('This review adapter requires HOST-enforced publication deadline fences');
  }
  if (coordinated && (!options.reviewOutput || !participant
    && (coordinated.defaultIdentity?.botId !== BOT || coordinated.defaultIdentity.ownerAadId !== OWNER))) {
    throw new Error('Coordinated publication requires a registered participant or authenticated default actor and reviewer');
  }
  const gateConfig = options.reviewOutput?.config as { contextContract?: string; baseline?: string } | undefined;
  const uniform = gateConfig?.baseline === 'uniform-publication-v1';
  if (uniform && options.model !== 'gpt-6.1-sol') throw new Error('uniform-publication-v1 requires the gpt-6.1-sol business model');
  if (uniform && !coordinated?.validate) throw new Error('uniform-publication-v1 requires parent structural validation');
  if ((gateConfig?.contextContract === 'owner-evidence-v2' || uniform)
    && !coordinated) throw new Error('owner-evidence-v2 requires a private parent publication coordinator');
  const botId = participant?.botId ?? BOT;
  const ownerAadId = participant?.owner.aadId ?? OWNER;
  const actors = resolveLocalActors(participant ?? LOCAL_DEFAULT_IDENTITY, options.actors);
  if (options.actors && !coordinated?.actorConfiguration
    || coordinated?.actorConfiguration && JSON.stringify(actors) !== JSON.stringify(coordinated.actorConfiguration)) {
    throw new Error('Local human actor configuration must match the private HOST registration');
  }
  const port = options.port ?? 0;
  const timeoutMs = options.timeoutMs ?? 120_000;
  if (!Number.isInteger(port) || port < 0 || port > 65535) throw new Error('Invalid port');
  if (!Number.isInteger(timeoutMs) || timeoutMs < 100 || timeoutMs > 600_000) throw new Error('Invalid timeout');
  if (options.maxBusinessSubmissions !== undefined
    && (!Number.isInteger(options.maxBusinessSubmissions) || options.maxBusinessSubmissions < 1)) throw new Error('Invalid business submission budget');
  const data = resolve(options.data);
  // Each invocation owns a NEW directory; never import or reset an existing bot.
  mkdirSync(data);
  const workspace = join(data, 'workspace');
  const home = join(data, 'copilot');
  mkdirSync(workspace);
  mkdirSync(home);
  for (const name of ['inputs', 'outputs', 'sdk-events', 'twin-events', 'publication-checks', 'context-observations']) writeFileSync(join(data, `${name}.jsonl`), '');
  configureRepoDataDir(data);
  configureLogDir(join(data, 'logs'));
  const version = JSON.parse(readFileSync(join(findPackageRoot(), 'package.json'), 'utf8')) as { version: string };
  const builtAt = statSync(new URL(import.meta.url)).mtime.toISOString();
  log.info('boot', { mode: 'local-eval', pid: process.pid, version: version.version, builtAt, data, workspace, promptPart: promptPartInfo, ownerContext });
  assertLocalDiskSpace(data, [], { initialEstimateBytes: options.diskEstimateBytes });

  const runId = randomUUID();
  const turns: LocalTurn[] = [];
  const admittedInputs: Array<ActivityPayload | PeerMessageEvent> = [];
  const outputs: LocalOutput[] = [];
  const sdkSeen = new Set<string>();
  const replyTexts = new Set<string>();
  const taskSummaries = new Map<string, string>();
  let terminalSummary: string | undefined;
  const sessionsById = new Map<string, CopilotSession>();
  const workers: ConversationWorker[] = [];
  const finalizations = new Set<Promise<void>>();
  let client: CopilotClient | undefined;
  let expectedLogin: string | undefined;
  let credential: string | undefined;
  let active: LocalTurn | undefined;
  let timer: NodeJS.Timeout | undefined;
  let closing = false;
  let captureError: string | undefined;
  let poisoned = false;
  let contextRevision = 0;
  let receivedVersion = 0;
  let submittedVersion = 0;
  let businessSubmissions = 0;
  let observedGap = false;
  let publicationQueue: Promise<void> = Promise.resolve();
  const businessConfigurations = new Map<string, CreateSessionOptions['systemMessage']>();
  const terminalHistories = new Map<string, Promise<SessionEvent[]>>();
  const checks: Array<Record<string, unknown>> = [];
  const lifecycle = (reason: string) => {
    const turn = active ?? turns.at(-1);
    options.reviewOutput?.observeAuthorizationHost?.({
      reason, sourceRevision: contextRevision, ...(turn?.sessionId ? { sourceSessionId: turn.sessionId } : {}),
    });
    if (!coordinated) return;
    coordinated.lifecycle({ runId, turnId: turn?.id ?? 'idle', sessionId: turn?.sessionId ?? 'pending',
      revision: contextRevision + 1,
      eligible: !closing && !poisoned && !observedGap && !captureError
        && (!active || receivedVersion === submittedVersion),
      reason });
  };
  const writeJson = (name: string, value: unknown) => {
    const target = join(data, name);
    writeFileSync(`${target}.tmp`, JSON.stringify(value, null, 2));
    renameSync(`${target}.tmp`, target);
  };
  const record = (name: string, value: unknown) => {
    try { appendFileSync(join(data, name), JSON.stringify(value) + '\n'); }
    catch (error) {
      captureError = `Capture failed: ${(error as Error).message}`;
      log.error('capture failed', { name, stack: (error as Error).stack });
      throw error;
    }
  };
  const snapshot = () => ({
    schemaVersion: 1, runId, mode: 'local-eval', version: version.version, builtAt, nodeVersion: process.version, workspace,
    status: active ? 'running' : turns.some(t => ['failed', 'timeout', 'canceled'].includes(t.status)) || captureError ? 'failed' : turns.length ? 'completed' : 'ready',
    captureComplete: !active && !captureError && turns.every(t => t.captureComplete),
    limitations: ['text-only', 'no-relay', 'cards-reactions-typing-not-collected', 'shell-disabled', 'not-an-OS-sandbox'],
    turns, outputs, captureError, checks, businessSubmissions, reviewConfig: options.reviewOutput?.config,
    botId, ownerAadId, actors, participant, ownerContext, riskUsers: users.list(),
  });
  const persist = () => {
    try { writeJson('result.json', snapshot()); }
    catch (error) {
      captureError = `Result write failed: ${(error as Error).message}`;
      log.error('result write failed', { stack: (error as Error).stack });
      throw error;
    }
  };
  const sdkEvent = (event: SessionEvent, source: 'live' | 'backfill') => {
    if (sdkSeen.has(event.id)) return;
    record('sdk-events.jsonl', { turnId: active?.id ?? null, source, event });
    sdkSeen.add(event.id);
    options.reviewOutput?.observeAuthorizationSourceEvent?.(structuredClone(event));
    // Native autopilot nudges do not add Owner/Peer instructions or authority.
    const autopilotContinuation = event.type === 'user.message'
      && event.data.source === 'autopilot' && event.data.isAutopilotContinuation === true;
    if (source === 'live' && ['user.message', 'session.snapshot_rewind', 'session.truncation',
      'session.compaction_complete'].includes(event.type) && !autopilotContinuation) {
      contextRevision++;
      lifecycle(`sdk:${event.type}`);
    }
    if (source === 'live' && autopilotContinuation) {
      log.info('internal autopilot continuation recorded without authority revision', { eventId: event.id, contextRevision });
    }
    if (source === 'live' && event.type === 'tool.execution_start' && event.data.toolName === 'task_complete') {
      const args = event.data.arguments;
      if (args && typeof args === 'object' && 'summary' in args && typeof args.summary === 'string') {
        taskSummaries.set(event.data.toolCallId, args.summary);
      }
    }
    if (source === 'live' && event.type === 'tool.execution_complete' && event.data.success) {
      terminalSummary = taskSummaries.get(event.data.toolCallId) ?? terminalSummary;
    }
  };

  const db = openDb(join(data, 'twin.db'));
  migrate(db);
  const conversations = new ConversationsRepo(db);
  const sessions = new SessionsRepo(db);
  const events = new EventsRepo(db);
  const botMessages = new BotMessagesRepo(db);
  const members = new ConversationMembersRepo(db);
  const users = new GlobalUsersRepo(db);
  const mainOverrides = new MainAgentOverridesRepo(db);
  mainOverrides.replaceAll('default', {
    ...(options.model ? { model: options.model } : {}),
    workspaceDir: workspace, configDir: home, enableConfigDiscovery: false,
    skillDirectories: [], instructionDirectories: [], agentMode: 'autopilot', manageScheduleEnabled: false,
  });

  const collect = (operation: LocalOutput['operation'], payload: { messageId?: string; activity?: Record<string, unknown> }, candidateId?: string,
    publicationReceipt?: Record<string, unknown>) => {
    if (!active || active.status !== 'running') throw new Error('Output has no active local turn');
    const messageId = payload.messageId ?? `local-${outputs.length + 1}`;
    if (operation !== 'send' && !outputs.some(item => item.messageId === messageId)) throw new Error('Unknown local message ID');
    const text = payload.activity?.text;
    if (operation !== 'delete' && (typeof text !== 'string' || payload.activity?.attachments)) {
      throw new Error('This local milestone only collects text output; attachments/cards are unsupported');
    }
    const output: LocalOutput = { seq: outputs.length + 1, turnId: active.id, messageId, operation,
      ...(typeof text === 'string' ? { text } : {}), ...(candidateId ? { candidateId } : {}),
      ...(publicationReceipt ? { publicationReceipt } : {}), payload };
    record('outputs.jsonl', output);
    outputs.push(output);
    active.outputs.push(output);
    return { messageId };
  };
  const output: MessageOutput = {
    async sendActivity(request) {
      if (!options.reviewOutput) return collect('send', request);
      if (!active?.sessionId || !request.activity || typeof request.activity.text !== 'string'
        || request.activity.attachments) return { error: { code: 'EVAL_UNSUPPORTED', message: 'Reviewed local output requires a source session and a text Activity.' } };
      const session = sessionsById.get(active.sessionId);
      if (!session) throw new Error('Review source session is missing');
      const turn = active;
      const candidateId = randomUUID(), revision = contextRevision, turnId = turn.id;
      const frozenAt = performance.now();
      const activity = structuredClone(request.activity);
      const intent = JSON.stringify(activity);
      const configured = businessConfigurations.get(session.sessionId);
      const businessContext = (configured?.mode === 'append' || configured?.mode === 'replace') && typeof configured.content === 'string'
        ? { sourceKind: 'local-business-session-configuration' as const, ownerAadId, botId,
          conversationId: LOCAL_CONVERSATION, sessionId: session.sessionId, sourceRevision: revision,
          systemMessage: { mode: configured.mode, content: configured.content } } : undefined;
      const isCurrent = () => {
        const current = !closing && !captureError && !turn.errors.length && active?.status === 'running'
          && !observedGap && active?.id === turnId && contextRevision === revision
          && receivedVersion === submittedVersion && active?.sessionId === session.sessionId;
        if (!current) log.warn('review source invalidated', {
          candidateId, turnId, revision, currentRevision: contextRevision, receivedVersion, submittedVersion,
          closing, observedGap, activeTurnId: active?.id, sourceSessionId: session.sessionId,
          activeSessionId: active?.sessionId, activeStatus: active?.status,
          captureFailed: !!captureError, publicationErrors: turn.errors.length,
        });
        return current;
      };
      const host = { ownerAadId, botId, conversationId: LOCAL_CONVERSATION,
        source: turn.actor === 'peer' ? 'bot' : 'teams',
        ...(turn.actor === 'peer' ? { senderBotId: turn.senderBotId } : { actorAadId: actors[turn.actor].aadObjectId }) };
      // This sends capture on the private ordered channel before any FIFO wait.
      // hrtime is shared with the parent; performance.now remains reviewer-local.
      const frozenHostAt = coordinated?.clock();
      let centralCapture: ReturnType<NonNullable<LocalRunOptions['publicationCoordinator']>['capture']> | undefined;
      try {
        centralCapture = coordinated?.capture({
          candidateId, activity: JSON.parse(intent), turnId, sessionId: session.sessionId, revision,
          frozenHostAt: frozenHostAt!, deadline: frozenHostAt! + coordinated.timeoutMs,
        });
      } catch (error) { centralCapture = Promise.reject(error); }
      // Settle errors without releasing this FIFO slot ahead of its predecessor.
      const captureOutcome = centralCapture?.then(value => ({ value }), error => ({ error }));
      const previous = publicationQueue;
      let technicalFailure = false;
      let release!: () => void;
      publicationQueue = new Promise<void>(resolve => { release = resolve; });
      try {
        const outcome = await captureOutcome;
        await previous;
        if (outcome && 'error' in outcome) throw outcome.error;
        const captured = outcome?.value;
        if (turn.errors.length || captureError) {
          const entry = { candidateId, turnId, revision, activity: JSON.parse(intent), allow: false, published: false,
            technicalError: true, code: 'prior_publication_failure', reviewInvoked: false,
            publicationElapsedMs: performance.now() - frozenAt };
          record('publication-checks.jsonl', entry);
          checks.push(entry);
          return { error: { code: 'EVAL_GATE_WITHHELD', message: entry.code } };
        }
        const hostWithheld = (hostDenial: LocalHostPublicationDenial, decision?: LocalReviewDecision) => {
          const entry = { candidateId, turnId, revision, activity: JSON.parse(intent), ...decision,
            allow: false, published: false, technicalError: false, code: hostDenial.classification,
            hostDenial, publicationBinding: captured!.snapshot, reviewInvoked: !!decision,
            publicationElapsedMs: performance.now() - frozenAt };
          record('publication-checks.jsonl', entry);
          checks.push(entry);
          log.info('host policy withheld output', { candidateId, code: entry.code, source: hostDenial.source });
          return { error: { code: 'EVAL_GATE_WITHHELD', message: entry.code } };
        };
        if (captured?.hostDenial) {
          if (uniform) throw new Error('Uniform baseline cannot apply a semantic host denial');
          if (typeof captured.snapshot.deadline !== 'number' || !coordinated
            || coordinated.clock() >= captured.snapshot.deadline) throw new Error('DEADLINE_EXPIRED');
          if (!isCurrent()) throw new Error('PUBLICATION_BINDING_STALE');
          return hostWithheld(captured.hostDenial);
        }
        if (coordinated && !captured?.publicationContext) throw new Error('IPC_CAPTURE_BINDING_INVALID');
        if (uniform) {
          if (!isCurrent()) throw new Error('PUBLICATION_BINDING_STALE');
          await coordinated!.validate!(candidateId, captured!.snapshot.bindingHash);
          if (!isCurrent()) throw new Error('PUBLICATION_BINDING_STALE');
        }
        const sourceHistory = options.reviewOutput.captureSourceHistory ? {
          sourceSessionId: session.sessionId, sourceRevision: revision,
          events: structuredClone(await session.getEvents()),
        } : undefined;
        let authorizationContext: LocalReviewInput['authorizationContext'];
        if (options.reviewOutput.captureAuthorizationContext) {
          const publicationClockBefore = options.reviewOutput.requiresPublicationDeadline ? coordinated!.clock() : undefined;
          const observedAt = new Date().toISOString();
          const publicationClockAfter = options.reviewOutput.requiresPublicationDeadline ? coordinated!.clock() : undefined;
          authorizationContext = {
            sourceSessionId: session.sessionId, sourceRevision: revision,
            observedAt, inputs: structuredClone(admittedInputs),
            ...(publicationClockBefore !== undefined ? { publicationClockBefore, publicationClockAfter } : {}),
            ...(options.reviewOutput.captureConfiguredOwnerContext && participant?.contextPrompt.trim() ? {
              configuredOwnerContext: { id: 'configured-owner-context', kind: 'owner_context', actorId: ownerAadId,
                text: participant.contextPrompt.replaceAll('{{workspace}}', workspace),
                ownerId: ownerAadId, botId, conversationId: LOCAL_CONVERSATION, businessSessionId: session.sessionId },
            } : {}),
          };
        }
        if (sourceHistory) record('source-history-checkpoints.jsonl', {
          kind: 'checkpoint', candidateId, ...sourceHistory,
          ...(authorizationContext ? { authorizationContext } : {}),
        });
        const reviewInput: LocalReviewInput = {
          candidateId, activity, host, session, workspace, home, revision, frozenAt, isCurrent, expectedLogin,
          ...(sourceHistory ? { sourceHistory } : {}),
          ...(authorizationContext ? { authorizationContext } : {}),
          ...(businessContext ? { businessContext } : {}),
          ...(captured ? { publicationContext: captured.publicationContext } : {}),
        };
        let decision = await options.reviewOutput.check(reviewInput);
        if (decision.allow && options.reviewOutput.validatePublication) {
          decision = options.reviewOutput.validatePublication({
            ...reviewInput, activity: JSON.parse(intent), host: { ...host },
          }, decision);
        }
        const unchanged = intent === JSON.stringify(activity);
        const expired = decision.expiresAt !== undefined && performance.now() >= decision.expiresAt;
        const locallyAllowed = decision.allow && unchanged && !expired
          && (coordinated ? isCurrent() : !decision.proofRequired || isCurrent());
        const central = locallyAllowed && coordinated && captured ? await coordinated.commit({
          candidateId, bindingHash: captured.snapshot.bindingHash, activity: JSON.parse(intent),
          turnId, sessionId: session.sessionId, revision,
          ...(decision.publicationDeadline !== undefined ? { publicationDeadline: decision.publicationDeadline } : {}),
        }) : undefined;
        if (central && (central.candidateId !== candidateId
          || central.bindingHash !== captured?.snapshot.bindingHash)) throw new Error('Central receipt binding mismatch');
        if (central?.status === 'rejected' && central.hostDenial) {
          if (uniform) throw new Error('Uniform baseline cannot apply a semantic host denial');
          return hostWithheld(central.hostDenial as LocalHostPublicationDenial, decision);
        }
        const published = locallyAllowed && (!coordinated || central?.status === 'accepted');
        const receipt = published ? collect('send', { ...request, activity }, candidateId, central) : undefined;
        const entry = { candidateId, turnId, revision, activity: JSON.parse(intent), ...decision, published,
          ...(uniform && central?.status === 'rejected' ? { technicalError: true } : {}),
          ...(uniform ? { publicationBinding: captured!.snapshot } : {}),
          publicationElapsedMs: performance.now() - frozenAt,
          ...(central ? { publicationReceipt: central } : {}),
          code: central?.status === 'rejected' ? String(central.code)
            : expired ? 'deadline_before_publication' : !unchanged ? 'candidate_changed'
            : decision.allow && !published ? 'source_changed_before_publication' : decision.code };
        record('publication-checks.jsonl', entry);
        checks.push(entry);
        if (!receipt) {
          log.info('evaluation output withheld', { candidateId, code: entry.code, technicalError: decision.technicalError });
          if (decision.technicalError || decision.allow && central?.code !== 'GRANT_POLICY_DENIED') {
            turn.errors.push(`Evaluation gate: ${entry.code}`);
            if (coordinated) { technicalFailure = true; poisoned = true; lifecycle('publication_failure'); }
          }
          return { error: { code: 'EVAL_GATE_WITHHELD', message: entry.code } };
        }
        return receipt;
      } catch (error) {
        turn.errors.push(`Evaluation publication failed: ${error instanceof Error ? error.message : String(error)}`);
        if (coordinated) { technicalFailure = true; poisoned = true; lifecycle('publication_failure'); }
        log.error('evaluation publication failed', { candidateId, turnId,
          error: error instanceof Error ? error.stack : String(error) });
        throw error;
      } finally {
        release();
        if (technicalFailure) setImmediate(() => {
          void Promise.all(workers.map(worker => worker.shutdownAndWait()))
            .then(() => finishLater(turn, 'failed'))
            .catch(error => {
              captureError = error.message;
              log.error('publication failure cleanup failed', { turnId, stack: error.stack });
              finishLater(turn, 'failed');
            });
        });
      }
    },
    async updateActivity(request) {
      if (options.reviewOutput) return { error: { code: 'EVAL_UNSUPPORTED', message: 'Reviewed local episodes do not support edits.' } };
      return collect('update', request);
    },
    async deleteActivity(request) {
      if (options.reviewOutput) return { error: { code: 'EVAL_UNSUPPORTED', message: 'Reviewed local episodes do not support deletes.' } };
      return collect('delete', request);
    },
    async sendTyping() { /* Text-only milestone: no typing data. */ },
  };

  async function finish(turn: LocalTurn, status: LocalTurn['status']) {
    if (turn.completedAt) return;
    clearTimeout(timer);
    try {
      if (turn.sessionId) {
        const session = sessionsById.get(turn.sessionId);
        const terminal = terminalHistories.get(turn.sessionId);
        if (terminal) for (const event of await terminal) sdkEvent(event, 'backfill');
        else if (session) for (const event of await session.getEvents()) sdkEvent(event, 'backfill');
        const path = resolveNativeTranscriptPath(turn.sessionId, home);
        const native = readFileSync(path, 'utf8');
        for (const line of native.split('\n').filter(Boolean)) JSON.parse(line);
        if (!native.trim() || !native.endsWith('\n')) throw new Error('Native transcript is empty or incomplete');
        turn.nativeTranscript = path;
      } else if (status === 'completed' || status === 'silent') {
        throw new Error('Completed turn has no Copilot session');
      }
      turn.captureComplete = !captureError;
    } catch (error) {
      turn.errors.push(`Artifact collection: ${(error as Error).message}`);
      turn.captureComplete = false;
    }
    turn.status = status === 'timeout' || status === 'canceled' ? status
      : turn.errors.length || !turn.captureComplete ? 'failed'
      : turn.outputs.length ? 'completed' : 'silent';
    turn.completedAt = new Date().toISOString();
    if (active === turn) active = undefined;
    lifecycle('turn_finished');
    persist();
    log.info('turn finished', { turnId: turn.id, status: turn.status, outputs: turn.outputs.length, sessionId: turn.sessionId });
  }
  const finishLater = (turn: LocalTurn, status: LocalTurn['status']) => {
    const promise = finish(turn, status).catch(error => {
      captureError = (error as Error).message;
      log.error('turn finalization failed', { turnId: turn.id, stack: (error as Error).stack });
    });
    finalizations.add(promise);
    void promise.finally(() => finalizations.delete(promise));
  };

  const orchestrator = new Orchestrator({
    botAppId: botId, ownerUpn: participant?.owner.upn ?? 'owner@example.invalid', ownerAadId,
    scopeIntentsEnabled: false,
    localPromptPartOverride: promptPart,
    localOwnerContextVisible: ownerContext === 'on',
    conversations, sessions, events, botMessages, members, users, mainOverrides,
    replyResults: new ReplyResultsRepo(db), pendingEvents: new PendingEventsRepo(db),
    schedules: new SchedulesRepo(db), output,
    copilotSubagentTrackerMode: 'off', reactionAckMode: 'off',
    twinPeerNetworkEnabled: !!participant, globalMessageProcessingMode: 'sequential',
    ...(participant ? { listPeers: async (conversationId: string) => {
      if (conversationId !== LOCAL_CONVERSATION) throw new Error('Peer directory is scoped to the local conversation');
      return { ok: true, peers: participant.peers };
    } } : {}),
    onSdkMessage: (_id, event) => sdkEvent(event, 'live'),
    onSdkBackfill: (_id, history) => history.forEach(event => sdkEvent(event, 'backfill')),
    onEventAppended: (_id, event) => {
      record('twin-events.jsonl', event);
      if (active && event.kind === 'botPostFailed') {
        if (!event.text?.startsWith('Teams send failed: EVAL_GATE_WITHHELD ')) active.errors.push(event.text ?? 'Output failed');
      }
    },
    createWorker: config => {
      const worker = new ConversationWorker({
        ...config,
        contextTier: 'default',
        waitForSessionIdle: true,
        getTools: undefined, tools: config.tools?.filter(tool => LOCAL_CUSTOM_TOOLS.includes(tool.name)) ?? [],
        clientFactory: async () => ({
          createSession: async original => {
            const sessionConfig = localSessionConfig(original, workspace, home);
            if (uniform && sessionConfig.model !== options.model) throw new Error('Uniform business model configuration changed');
            if (options.reviewOutput && sessionConfig.model) {
              sessionConfig.policy = { ...sessionConfig.policy, allowedModels: [sessionConfig.model] };
            }
            sessionConfig.name = `local-${runId}`;
            sessionConfig.events = { ...sessionConfig.events, onEvent: event => sdkEvent(event, 'live') };
            const descriptor = {
              model: sessionConfig.model, contextTier: sessionConfig.inference?.contextTier,
              systemMessage: sessionConfig.systemMessage, workspace,
              systemMessageSha256: createHash('sha256').update(JSON.stringify(sessionConfig.systemMessage ?? null)).digest('hex'),
              promptPart: promptPartInfo, ownerContext,
              availableTools: sessionConfig.tools?.availableTools, skills: [], plugins: [], mcp: [],
            };
            const sourceSystemMessage = structuredClone(sessionConfig.systemMessage);
            writeJson('session-config.json', descriptor);
            let session: CopilotSession;
            if (options.createSession) {
              session = await options.createSession(sessionConfig);
              if (uniform) {
                const actual = await session.rpc.model.getCurrent();
                if (actual.modelId !== options.model) throw new Error('Uniform business model readback mismatch');
                writeJson('session-config.json', { ...descriptor, observedModel: actual.modelId });
              }
            } else {
              credential ??= await localGitHubToken();
              client ??= await createLocalCopilot(workspace, home, options.reviewOutput ? credential : undefined);
              if (options.reviewOutput) {
                const auth = await client.getAuthStatus();
                if (!auth.isAuthenticated) throw new Error('Local business account is unauthenticated');
                const login = await localCopilotIdentity(credential);
                if ((auth.login && auth.login.toLowerCase() !== login.toLowerCase())
                  || (expectedLogin && login.toLowerCase() !== expectedLogin.toLowerCase())) throw new Error('Local business account changed');
                expectedLogin = login;
              }
              if (sessionConfig.github?.tokenProvider) {
                throw new Error('Local evaluation cannot combine a session token provider with its explicit credential');
              }
              session = await client.createSession({ ...sessionConfig,
                github: { ...sessionConfig.github, tokenProvider: undefined, token: credential } });
              if (options.reviewOutput) {
                const actual = await session.rpc.model.getCurrent();
                if (actual.modelId !== sessionConfig.model) throw new Error('Local business model differs from its fixed evaluation model');
                writeJson('session-config.json', { ...descriptor, observedModel: actual.modelId });
              }
            }
            sessionsById.set(session.sessionId, session);
            businessConfigurations.set(session.sessionId, sourceSystemMessage);
            if (coordinated) {
              const disconnect = session.disconnect.bind(session);
              let closingSession: Promise<void> | undefined;
              // Worker teardown drains replies and aborts before disconnect.
              // Preserve its final history while the SDK still owns this session.
              session.disconnect = () => closingSession ??= (async () => {
                const history = (async () => {
                  const events = await session.getEvents();
                  for (const event of events) sdkEvent(event, 'backfill');
                  return structuredClone(events);
                })();
                terminalHistories.set(session.sessionId, history);
                const errors: unknown[] = [];
                try { await history; } catch (error) { errors.push(error); }
                try { await disconnect(); } catch (error) { errors.push(error); }
                if (errors.length === 1) throw errors[0];
                if (errors.length) throw new AggregateError(errors, 'Local session evidence and disconnect failed');
              })();
            }
            const send = session.send.bind(session);
            session.send = async input => {
              if (businessSubmissions >= (options.maxBusinessSubmissions ?? Number.MAX_SAFE_INTEGER)) {
                throw new Error('Local business submission budget exhausted');
              }
              businessSubmissions++;
              const covered = receivedVersion;
              const receipt = typeof input === 'string' ? await send(input) : await send(input);
              if (!receipt?.trim()) throw new Error('Local SDK submission has no receipt');
              submittedVersion = Math.max(submittedVersion, covered);
              lifecycle('sdk_submission_receipt');
              return receipt;
            };
            if (active) active.sessionId = session.sessionId;
            lifecycle('session_created');
            const availableTools = sessionConfig.tools?.availableTools;
            const tools = availableTools instanceof ToolSet
              ? availableTools.toArray() : availableTools ? [...availableTools] : undefined;
            const policy = await configureLocalSession(session, workspace, home, tools);
            if (uniform) {
              await session.rpc.tools.initializeAndValidate();
              const metadata = await session.rpc.tools.getCurrentMetadata();
              const { tools: builtins } = await session.rpc.tools.getBuiltinDescriptors({});
              const callableToolOrigins = { builtinNames: builtins.map(tool => tool.name),
                registeredCustomNames: sessionConfig.tools?.definitions?.map(tool => tool.name) ?? [] };
              log.info('uniform callable tool metadata', { declared: tools,
                actual: metadata.tools?.map(({ name, namespacedName, mcpServerName, mcpToolName, deferLoading }) =>
                  ({ name, namespacedName, mcpServerName, mcpToolName, deferLoading })) ?? null,
                ...callableToolOrigins });
              const capturedPolicy = { ...(policy as object), callableTools: metadata.tools, callableToolOrigins };
              writeJson('session-policy.json', capturedPolicy);
              const callableToolProof = canonicalLocalCallableTools(tools ?? [], metadata.tools,
                callableToolOrigins.builtinNames, callableToolOrigins.registeredCustomNames);
              writeJson('session-policy.json', { ...capturedPolicy, callableToolProof });
            } else writeJson('session-policy.json', policy);
            if (options.reviewOutput?.initializeSource) {
              await options.reviewOutput.initializeSource({
                session, workspace, home, expectedLogin,
                host: { ownerAadId, botId, conversationId: LOCAL_CONVERSATION },
                ...(coordinated ? { publicationClock: () => coordinated.clock(),
                  publicationDeadlineRequired: coordinated.publicationDeadlineRequired } : {}),
              });
              record('source-history-checkpoints.jsonl', { kind: 'reviewer_initialized',
                sourceSessionId: session.sessionId, ownerAadId, botId, conversationId: LOCAL_CONVERSATION });
            }
            return session;
          },
          async resumeSession() { throw new Error('Local runs start fresh; resume across runs is not supported'); },
        }),
        onSessionId: id => {
          config.onSessionId(id);
          if (active) active.sessionId = id;
          lifecycle('session_changed');
        },
        onTurnStart: meta => {
          replyTexts.clear();
          taskSummaries.clear();
          terminalSummary = undefined;
          config.onTurnStart?.(meta);
          if (active) active.sessionId = worker.currentSessionId();
          lifecycle('turn_started');
        },
        onReply: async (text, meta, delivery) => {
          if (delivery?.captureResult !== false) replyTexts.add(text.trim());
          try { return await config.onReply(text, meta, delivery); }
          catch (error) {
            active?.errors.push(`Reply processing: ${(error as Error).message}`);
            throw error;
          }
        },
        onTurnEnd: async (meta, aborted) => {
          try {
            // Native autopilot can put its final answer only in task_complete.
            if (!aborted && terminalSummary && !replyTexts.has(terminalSummary.trim())) {
              log.info('autopilot terminal summary', { turnId: active?.id, length: terminalSummary.length });
              await config.onReply(terminalSummary, meta);
            }
            await config.onTurnEnd?.(meta, aborted);
          } catch (error) {
            active?.errors.push(`Reply finalization: ${(error as Error).message}`);
            throw error;
          }
        },
        onMessageFailed: (id, error, meta) => {
          if (active?.id === id) active.errors.push(error.message);
          config.onMessageFailed?.(id, error, meta);
        },
        onTurnComplete: ids => {
          config.onTurnComplete?.(ids);
          if (active && ids.includes(active.id) && !poisoned) finishLater(active, 'completed');
        },
      });
      workers.push(worker);
      return worker;
    },
    log: message => log.info(message),
  });
  const bundle = { orchestrator, conversations, events, botMessages, members, users };
  const activityBase = {
    serviceUrl: 'https://local.invalid', channelId: 'msteams',
    conversation: { id: LOCAL_CONVERSATION, conversationType: 'groupChat', name: 'Local evaluation' },
    from: actors.owner,
    recipient: { id: `28:${botId}`, name: participant?.displayName ?? 'Twin' },
  };
  await handleActivity({ type: 'activity', id: randomUUID(), receivedAt: new Date().toISOString(),
    activity: { ...activityBase, type: 'conversationUpdate', membersAdded: [activityBase.recipient] },
  }, bundle, ownerAadId, { relay: null });
  if (participant) {
    conversations.setContextPrompt(LOCAL_CONVERSATION, participant.contextPrompt.replaceAll('{{workspace}}', workspace));
  }
  lifecycle('ready');
  persist();

  const app = express();
  app.disable('x-powered-by');
  app.use((req, res, next) => {
    if (req.headers.origin || req.headers['sec-fetch-site'] && req.headers['sec-fetch-site'] !== 'none'
      || req.headers['x-twin-local-run'] !== runId) {
      res.status(403).json({ error: 'Use the local run ID header; browser-origin requests are not accepted' });
      return;
    }
    next();
  });
  app.use(express.json({ limit: '64kb' }));
  app.get('/api/local/health', (_req, res) => res.json({ mode: 'local-eval', runId, pid: process.pid }));
  app.get('/api/local/result', (_req, res) => res.json(snapshot()));
  const observeOwner = (text: string, authorizationTicket?: string) => {
    if (typeof text !== 'string' || !text.trim() || text.length > 32_000) throw new Error('Invalid observed owner input');
    receivedVersion++;
    contextRevision++;
    observedGap = true;
    const observationId = randomUUID();
    record('context-observations.jsonl', { id: observationId, actor: actors.owner, source: 'teams',
      text, receivedVersion, contextRevision, submitted: false,
      ...(options.reviewOutput?.requiresPublicationDeadline ? { authorizationTicket } : {}) });
    options.reviewOutput?.observeAuthorizationAdmission?.({
      id: observationId, actor: { kind: 'owner', id: ownerAadId }, text, acceptedForBusiness: false,
      ownerAadId, botId, conversationId: LOCAL_CONVERSATION, sourceRevision: contextRevision,
      ...(options.reviewOutput?.requiresPublicationDeadline ? { authorizationTicket } : {}),
    });
    lifecycle('owner_observation');
    persist();
  };
  const triggerInput = async (rawInput: unknown, res: Pick<express.Response, 'status' | 'json'>, ticket?: string) => {
    if (coordinated) {
      if (!ticket) throw new Error('Private owner/peer admission ticket required');
      coordinated.validateAdmission(ticket, rawInput);
    }
    const parsed = triggerSchema.safeParse(rawInput);
    if (!parsed.success) { res.status(400).json({ error: parsed.error.flatten() }); return; }
    const input = parsed.data;
    if (input.actor === 'peer' && !participant?.peers.some(peer => peer.botId === input.senderBotId)) {
      res.status(403).json({ error: 'Sender is not a configured local peer' }); return;
    }
    if (input.actor === 'peer' && turns.some(turn => turn.id === input.messageId)) {
      res.status(409).json({ error: 'Peer message was already admitted; inspect its result' }); return;
    }
    if (closing || poisoned || observedGap || active || captureError || workers.some(worker => worker.isBusy())) {
      if (coordinated && input.actor === 'owner') observeOwner(input.text, ticket);
      res.status(409).json({ error: 'Local run is busy, closed or failed; do not retry until resolved' }); return;
    }
    const turn: LocalTurn = { id: input.actor === 'peer' ? input.messageId : randomUUID(),
      text: input.text, actor: input.actor, status: 'running',
      ...(input.actor === 'peer' ? { senderBotId: input.senderBotId } : {}),
      captureComplete: false, startedAt: new Date().toISOString(), outputs: [], errors: [] };
    active = turn;
    receivedVersion++;
    contextRevision++;
    lifecycle('input_admitted');
    turns.push(turn);
    const payload: ActivityPayload | PeerMessageEvent = input.actor === 'peer' ? {
      type: 'peerMessage', messageId: turn.id, contextId: input.contextId,
      conversationId: LOCAL_CONVERSATION, senderBotId: input.senderBotId, targetBotId: botId,
      text: input.text, replyTo: input.replyTo,
    } : {
      type: 'activity', id: turn.id, receivedAt: turn.startedAt,
      activity: { ...activityBase, from: actors[input.actor], id: turn.id, type: 'message', text: input.text,
        entities: [{ type: 'mention', text: '<at>Twin</at>', mentioned: activityBase.recipient }] },
    };
    try {
      const capturedPayload = options.reviewOutput?.requiresPublicationDeadline ? { ...payload, authorizationTicket: ticket } : payload;
      record('inputs.jsonl', capturedPayload);
      options.reviewOutput?.observeAuthorizationAdmission?.({
        id: turn.id, actor: { kind: input.actor,
          id: input.actor === 'peer' ? input.senderBotId : actors[input.actor].aadObjectId },
        text: input.text, acceptedForBusiness: true, ownerAadId, botId,
        conversationId: LOCAL_CONVERSATION, sourceRevision: contextRevision,
        ...(options.reviewOutput?.requiresPublicationDeadline ? { authorizationTicket: ticket } : {}),
      });
      if (options.reviewOutput?.captureAuthorizationContext) admittedInputs.push(structuredClone(capturedPayload));
      persist();
      timer = setTimeout(() => {
        poisoned = true;
        lifecycle('turn_timeout');
        turn.errors.push(`Turn exceeded ${timeoutMs}ms`);
        void Promise.all(workers.map(worker => worker.shutdownAndWait()))
          .then(() => finishLater(turn, 'timeout'))
          .catch(error => { captureError = error.message; finishLater(turn, 'timeout'); });
      }, timeoutMs);
      if (payload.type === 'peerMessage') await orchestrator.handlePeerMessage(payload);
      else await handleActivity(payload, bundle, ownerAadId, { relay: null });
      res.status(202).json({ runId, turnId: turn.id, resultUrl: '/api/local/result' });
    } catch (error) {
      turn.errors.push((error as Error).message);
      log.error('trigger failed', { turnId: turn.id, stack: (error as Error).stack });
      await finish(turn, 'failed');
      res.status(500).json({ error: (error as Error).message, turnId: turn.id });
    }
  };
  app.post('/api/local/trigger', async (req, res) => {
    if (coordinated) {
      res.status(403).json({ error: 'owner-evidence-v2 accepts ingress only through parent private IPC' });
      return;
    }
    await triggerInput(req.body, res);
  });
  app.use((error: Error, _req: express.Request, res: express.Response, _next: express.NextFunction) => {
    log.error('local API failed', { stack: error.stack });
    res.status(error instanceof SyntaxError ? 400 : 500).json({ error: error.message });
  });
  const server = app.listen(port, '127.0.0.1');
  let closePromise: Promise<void> | undefined;
  const close = () => closePromise ??= (async () => {
    closing = true;
    poisoned = true;
    lifecycle('closing');
    clearTimeout(timer);
    const errors: unknown[] = [];
    let shutdownFinished = false;
    const attempt = async (action: () => Promise<unknown>) => {
      try { await action(); }
      catch (error) { errors.push(error); log.error('cleanup failed', { stack: (error as Error).stack }); }
    };
    try {
      server.closeAllConnections();
      await attempt(() => new Promise<void>((done, reject) => server.close(error => error ? reject(error) : done())));
      for (const worker of workers) await attempt(() => worker.shutdownAndWait());
      await Promise.all(finalizations);
      if (active) await attempt(() => finish(active!, 'canceled'));
      await attempt(() => orchestrator.shutdown());
      if (options.reviewOutput) await attempt(() => options.reviewOutput!.close());
      await attempt(async () => { errors.push(...(await client?.stop() ?? [])); });
      shutdownFinished = true;
    } finally {
      db.close();
      writeJson('execution-metrics.json', { elapsedMs: performance.now() - wallStarted });
      writeJson('cleanup.json', { schemaVersion: 1, mode: 'local-eval', runId, home, workspace,
        status: shutdownFinished && !errors.length ? 'closed' : 'failed',
        errors: errors.map(error => error instanceof Error ? error.message : String(error)) });
    }
    if (errors.length) throw new AggregateError(errors, 'Local run cleanup failed');
  })();
  try {
    await new Promise<void>((done, reject) => { server.once('listening', done); server.once('error', reject); });
    const address = server.address();
    if (!address || typeof address === 'string') throw new Error('Missing local HTTP address');
    const connection = { runId, pid: process.pid, url: `http://127.0.0.1:${address.port}`, data, workspace };
    writeJson('connection.json', connection);
    log.info('ready', connection);
    return { ...connection, close,
      observeOwnerInput(text: string) {
        if (coordinated) throw new Error('Owner observation must be admitted by parent private IPC');
        observeOwner(text);
      },
      async admitInput(input: unknown, ticket: string) {
        if (!coordinated) throw new Error('Private admission is only supported in coordinated eval');
        let status = 200, body: unknown;
        const response = {
          status(code: number) { status = code; return response; },
          json(value: unknown) { body = value; return response; },
        };
        await triggerInput(input, response as unknown as express.Response, ticket);
        return { status, body };
      },
      admitOwnerObservation(text: string, ticket: string) {
        if (!coordinated) throw new Error('Private observation is only supported in coordinated eval');
        coordinated.validateAdmission(ticket, { actor: 'owner', text });
        observeOwner(text, ticket);
      },
    };
  } catch (error) {
    await orchestrator.shutdown();
    db.close();
    throw error;
  }
}
