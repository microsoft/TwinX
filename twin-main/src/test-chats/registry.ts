// Copyright (c) Microsoft Corporation.
// Licensed under the MIT License.

// In-memory registry of ConversationWorkers for persistent test chats.
//
// Each test chat is a sandbox conversation that:
//  - shares the main agent + sub-agent registry with production
//  - inherits the base conversation's contextPrompt as its conv-context
//  - has its own SDK session (resumed across process restarts via sdkSessionId)
//  - has its own sub-agent session pool (conversationId = 'test.<id>' →
//    enforced isolation via SubAgentCallsRepo.ownsSession)
//  - NEVER posts to Teams — onReply writes to test_chat_events + SSE only
//
// Workers are spawned lazily on first turn and live in-memory; restart =
// shutdown the worker (next turn re-spawns with fresh .md files).

import type { SessionEvent } from '@microsoft/copilot-sdk';
import { ConversationWorker, isRpcControlTimeoutError, type WorkerOptions } from '../agent/worker.js';
import type { UpdateIdleBlocker } from '../agent/orchestrator.js';
import type { NativePermissionManager } from '../agent/native-permissions.js';
import type { NativeElicitationManager } from '../agent/native-elicitations.js';
import { classifyLlmMessage } from '../agent/message-dispatcher.js';
import type { MessageAdmission } from '../agent/message-dispatcher.js';
import { buildActorContext, wrapPrompt, type Provenance } from '../agent/provenance.js';
import {
  composeMainPrompt, loadEffectiveMainAgent, loadPart, loadBotPersona, loadCustomMainPrompt,
  resolveConversationModelConfig,
} from '../agent-files/index.js';
import { buildScheduleTools } from '../agent/schedule-tools.js';
import type { SchedulesRepo } from '../schedule/repo.js';
import { applyWorkiqMcpPolicy, resolveMcpServers, WORKIQ_MCP_ID } from '../agent/builtin-mcp.js';
import { buildConsoleSettingsTools } from '../agent/console-settings-tools.js';
import type { ConsoleSettings } from '../console-settings.js';
import { buildConversationMemberTools } from '../agent/conversation-member-tools.js';
import { BUILTIN_SKILLS_DIR, buildHandbookTools, mergeSkillDirectories } from '../agent/handbook-tools.js';
import { buildPeerTools, type PeerMentionTargets } from '../agent/peer-tools.js';
import { buildPeerV2Tools } from '../agent/peer-v2-tools.js';
import type { PeerTransport } from '../peer-transport.js';

export type TestChatRelay = PeerTransport & {
  readHandbook?: (slug?: string) => Promise<{ data: unknown; sourceUrl: string }>;
};
import type { ConversationMembersRepo } from '../repo/conversation-members.js';
import { currentConversationContext, type RuntimeUrls } from '../conversation-context.js';
import { parseAssistantMessages, isFilteredByMonologueFilter, contentToText, type Envelope } from '../agent/response-envelope.js';
import {
  resolveEffectiveMessageProcessingMode,
  resolveEffectiveSteeringProfile,
  resolveMonologueFilterEnabled,
  type GlobalMessageProcessingMode,
  type SuggestedActionsMode,
} from '../config.js';
import { buildImageAttachmentActivity, toPublicLocalImageError } from '../agent/image-attachment.js';
import { imageMarkerText, planMarkdownDelivery } from '../agent/markdown-images.js';
import { replySuggestedActions, SUGGESTED_ACTIONS_FOLLOWUP_TEXT } from '../agent/mention-render.js';
import { MonologueBuffer, isSubstantialInterim } from '../agent/monologue-buffer.js';
import { channelScopeId, peerDirectoryConversationId, type ConversationsRepo } from '../repo/conversations.js';
import type { TestChatsRepo } from '../repo/test-chats.js';
import { testChatConversationId } from '../repo/test-chats.js';
import type { TestChatEventsRepo, TestChatEventRow } from '../repo/test-chat-events.js';
import type { LocalHistoryRepo } from '../repo/local-history.js';
import type { MainAgentOverridesRepo } from '../repo/main-agent-overrides.js';
import { getLogger, type Logger } from '../log.js';
import { resolveSandboxPolicy, type SandboxOverride } from '../agent/sandbox.js';
import type { InboundImage } from '../teams-attachments.js';
import {
  SessionLifecycleCoordinator,
  SessionLifecycleError,
  settleLifecycleOperations,
  type RuntimeRestartLockOptions,
  type SuspendedWorkers,
  type SessionLifecycleStatus,
} from '../agent/session-lifecycle.js';

export type TestChatLifecycleErrorCode =
  | 'TEST_CHAT_BUSY'
  | 'NO_TEST_CHAT_SESSION';

export class TestChatLifecycleError extends SessionLifecycleError<TestChatLifecycleErrorCode> {
  constructor(
    code: TestChatLifecycleErrorCode,
    message: string,
  ) {
    super(code, message);
    this.name = 'TestChatLifecycleError';
  }
}

export interface StartNewTestChatSessionResult {
  previousSdkSessionId: string | null;
  hadRunningWorker: boolean;
  boundaryEvent: TestChatEventRow;
}

export interface TestChatRegistryOptions {
  localHistory?: LocalHistoryRepo;
  getLocalHistoryEnabled?: () => boolean;
  botAppId?: string;
  botDisplayName?: string;
  runtimeUrls?: RuntimeUrls;
  ownerUpn: string;
  ownerAadId: string;
  botPersonaPath?: string;
  /** Path to the per-bot custom main-prompt overlay (ConfigPaths.customMainPromptPath).
   *  Test chats inherit the same overlay as production so previews match. */
  customMainPromptPath?: string;
  conversations: ConversationsRepo;
  members?: ConversationMembersRepo;
  getRelay?: () => TestChatRelay | null;
  getPeerMentionTargets?: (conversationId: string) => PeerMentionTargets;
  testChats: TestChatsRepo;
  testChatEvents: TestChatEventsRepo;
  /** Cron-schedule store, threaded into the sandbox's manage_cron_schedule
   *  tool. Schedules created in a test chat are scoped to the synthetic
   *  test-chat conversationId, so they never touch the production conv. */
  schedules: SchedulesRepo;
  /** Fan-out: every test_chat_events row written, for SSE. */
  onEventAppended?: (testChatId: string, row: TestChatEventRow) => void;
  /** Fan-out: every SDK session event from a test chat worker, for SSE. */
  onSdkMessage?: (testChatId: string, event: SessionEvent) => void;
  /** Shared pending native permission manager (local Console only for test chats). */
  nativePermissions?: NativePermissionManager;
  /** Shared pending native elicitation manager (local Console only for test chats). */
  nativeElicitations?: NativeElicitationManager;
  /** Fan-out: one-shot SDK history backfill (snapshot-only, no SSE/JSONL),
   *  fired after each test-chat worker (re)creates its session. */
  onSdkBackfill?: (testChatId: string, events: SessionEvent[]) => void;
  /** Best-effort reset of the in-memory SDK debug snapshot. */
  onSessionReset?: (testChatId: string) => void;
  sandboxOverride?: SandboxOverride;
  dataDir?: string;
  /** Returns the orchestrator's live message-editing flag so test chats compose
   *  the SAME response-format (with/without edit instructions) as production.
   *  Omit → off (agent only sends new messages). */
  getMessageEditingEnabled?: () => boolean;
  getTwinPeerNetworkEnabled?: () => boolean;
  getTwinPeerV2Enabled?: (conversationId: string) => boolean;
  getPeerNetworkPromptPart?: (conversationId: string) => ReturnType<typeof loadPart> | undefined;
  /** Returns the live global message-processing override. `per-conv` keeps the
   * base conversation's mode and profile. */
  getGlobalMessageProcessingMode?: () => GlobalMessageProcessingMode;
  getSuggestedActionsMode?: () => SuggestedActionsMode;
  /** Returns the orchestrator's live monologue-filter flag so test
   *  chats filter monologue/process-only replies the SAME way
   *  production does. Omit → resolves to the same DEFAULT ON as production
   *  (see `resolveMonologueFilterEnabled`). */
  getMonologueFilterEnabled?: () => boolean;
  /** Per-slug runtime override store, shared with the production orchestrator,
   *  so test chats preview the SAME effective main-agent config as production.
   *  Omit to use the file frontmatter verbatim. */
  mainOverrides?: MainAgentOverridesRepo;
  /** Test seam for constructing controlled workers. */
  createWorker?: (options: WorkerOptions) => ConversationWorker;
  log?: (line: string) => void;
}

interface Entry {
  worker: ConversationWorker;
  baseConversationId: string;
}

export class TestChatRegistry {
  lastUpdateActivityAt = Date.now();
  setBotDisplayName(displayName: string): void {
    const trimmed = displayName.trim();
    if (!trimmed) return;
    this.opts.botDisplayName = trimmed;
  }
  hasRunningTurns(): boolean {
    return this.lifecycle.hasMaintenance() || [...this.workers.values()].some(entry => entry.worker.isBusy());
  }
  runningTestChatBlockers(): UpdateIdleBlocker[] {
    const out: UpdateIdleBlocker[] = [];
    const maint = this.lifecycle.maintenanceSnapshot();
    let coveredMaintenance = false;
    for (const [id, entry] of this.workers.entries()) {
      const locked = this.lifecycle.isLocked(id);
      if (!entry.worker.isBusy() && (maint.global || !locked)) continue;
      if (locked) coveredMaintenance = true;
      const row = this.opts.testChats.get(id);
      out.push({
        kind: 'test-chat',
        id,
        title: row?.displayName?.trim() || id,
        detail: locked ? 'Test chat maintenance' : 'Test chat active',
        teamsThreadUrl: null,
        consolePath: row
          ? `#/conversations/${encodeURIComponent(row.baseConversationId)}?branch=${encodeURIComponent(id)}`
          : '#/test-chats',
        canStop: !locked && !!row && entry.worker.isTurnInFlight(),
      });
    }
    if (maint.global || (this.lifecycle.hasMaintenance() && !coveredMaintenance)) {
      out.push({
        kind: 'system',
        id: 'test-chat-maintenance',
        title: 'Test chats',
        detail: 'Maintenance',
        teamsThreadUrl: null,
        consolePath: '#/test-chats',
        canStop: false,
      });
    }
    return out;
  }
  maintenanceSnapshot() { return this.lifecycle.maintenanceSnapshot(); }
  private consoleSettings?: ConsoleSettings;
  setConsoleSettings(settings: ConsoleSettings) { this.consoleSettings = settings; }
  private workers = new Map<string, Entry>();
  private readonly lifecycle = new SessionLifecycleCoordinator();
  /** Monologue-filter last-block buffer, keyed by testChatId. Mirrors the
   *  orchestrator: holds the most recent bare-prose block whose turn position
   *  isn't decided yet — delivered at turn end if final, filtered when a later
   *  block arrives, discarded on abort. Only populated while the filter is on. */
  private mono = new MonologueBuffer<undefined>();
  private readonly log: (line: string) => void;
  private readonly flog: Logger;

  constructor(private readonly opts: TestChatRegistryOptions) {
    this.log = opts.log ?? ((line) => console.log(line));
    this.flog = getLogger('test-chat-registry');
  }

  startDiagnosticChat(baseConversationId: string, text: string, displayName: string, images?: InboundImage[]): string {
    const chat = this.opts.testChats.insert({ baseConversationId, displayName });
    try {
      this.pushUserTurn(chat.id, text, images);
    } catch (error) {
      this.flog.error('diagnostic test chat start failed', { testChatId: chat.id,
        error: error instanceof Error ? error.stack : String(error) });
      throw new Error(`Diagnostic test chat ${chat.id} was created, but could not start. Open it in the local console before retrying.`,
        { cause: error });
    }
    return chat.id;
  }

  /** Push a user turn. Spawns a worker lazily if needed. Returns the
   *  appended user-side event row so the caller can stream it. */
  pushUserTurn(testChatId: string, text: string, images?: InboundImage[]): TestChatEventRow {
    this.lastUpdateActivityAt = Date.now();
    const row = this.opts.testChats.get(testChatId);
    if (!row) throw new Error(`unknown test chat ${testChatId}`);
    this.lifecycle.assertUnlocked(testChatId, () => this.busyError());

    // Record the user-side event first so the SSE stream sees it immediately.
    const eventRow = this.opts.testChatEvents.append({
      testChatId,
      source: 'user',
      actorKind: 'user',
      actorName: this.opts.ownerUpn,
      kind: 'message',
      text,
      raw: { from: 'test-chat web ui', ...(images?.length ? { images } : {}) },
    });
    this.opts.testChats.touchLastEvent(testChatId);
    try { this.opts.onEventAppended?.(testChatId, eventRow); } catch { /* swallow */ }

    // Wrap with TWIN-CTX so the agent knows it's running in a test chat
    // and knows the base conversation context. We deliberately reuse the
    // base conversation's displayName/kind for the chat label — that's the
    // closest stable identifier for "what would Bob see if this were real".
    const baseConv = this.opts.conversations.get(row.baseConversationId);
    const chatLabel = baseConv?.displayName
      ? `Test of ${baseConv.displayName}`
      : `Test chat ${testChatId.slice(0, 8)}`;
    const provenance: Provenance = {
      source: 'test-chat',
      chat: { kind: baseConv?.kind ?? 'unknown', label: chatLabel },
      actor: buildActorContext({
        source: 'test-chat',
        ownerAadId: this.opts.ownerAadId,
        name: this.opts.ownerUpn,
        aadId: this.opts.ownerAadId,
      }),
      scenario: `test-chat:${testChatId}`,
      ts: Date.now(),
    };
    const wrapped = wrapPrompt(provenance, text);

    const worker = this.getOrSpawnWorker(testChatId);
    worker.pushUserTurn(
      wrapped,
      {
        source: 'test-chat',
        actorAadId: this.opts.ownerAadId,
        originEventId: eventRow.id,
      },
      images?.map(image => ({ type: 'file' as const, path: image.path, displayName: image.name })),
      this.resolveMessageAdmission(testChatId, row.baseConversationId, 'test-chat'),
    );
    return eventRow;
  }

  /** Fire a synthetic "schedule" turn into a test chat, mirroring how the
   *  production scanner dispatches `orchestrator.handle({ provenanceSource:
   *  'schedule', ... })` — but staying in the sandbox. The event lands as
   *  source='schedule' with the schedule's name, and the provenance the
   *  agent sees has source='schedule' too. */
  pushScheduledTurn(testChatId: string, text: string, opts: { scheduleId: string; scheduleName: string }): TestChatEventRow {
    const row = this.opts.testChats.get(testChatId);
    if (!row) throw new Error(`unknown test chat ${testChatId}`);
    this.lifecycle.assertUnlocked(testChatId, () => this.busyError());

    const actorLabel = `Schedule: ${opts.scheduleName}`;
    const eventRow = this.opts.testChatEvents.append({
      testChatId,
      source: 'schedule',
      actorKind: 'system',
      actorName: actorLabel,
      kind: 'message',
      text,
      raw: { scheduleId: opts.scheduleId, fromSchedule: true },
    });
    this.opts.testChats.touchLastEvent(testChatId);
    try { this.opts.onEventAppended?.(testChatId, eventRow); } catch { /* swallow */ }

    const baseConv = this.opts.conversations.get(row.baseConversationId);
    const chatLabel = baseConv?.displayName
      ? `Test of ${baseConv.displayName}`
      : `Test chat ${testChatId.slice(0, 8)}`;
    const provenance: Provenance = {
      source: 'schedule',
      chat: { kind: baseConv?.kind ?? 'unknown', label: chatLabel },
      actor: { kind: 'system', name: actorLabel },
      scenario: `test-chat:${testChatId} schedule:${opts.scheduleId}`,
      ts: Date.now(),
    };
    const wrapped = wrapPrompt(provenance, text);

    const worker = this.getOrSpawnWorker(testChatId);
    worker.pushUserTurn(
      wrapped,
      {
        source: 'schedule',
        scheduleId: opts.scheduleId,
        originEventId: eventRow.id,
      },
      undefined,
      this.resolveMessageAdmission(testChatId, row.baseConversationId, 'schedule'),
    );
    return eventRow;
  }

  /** Tear down the worker for this test chat. Next pushUserTurn re-spawns
   *  with fresh .md files. */
  async restart(testChatId: string): Promise<boolean> {
    return this.lifecycle.runExclusive(
      testChatId,
      () => this.busyError(),
      async () => {
        const entry = this.workers.get(testChatId);
        if (!entry) return false;
        if (entry.worker.hasIsolatedSessionInitialization?.()) {
          throw new TestChatLifecycleError(
            'TEST_CHAT_BUSY',
            'Copilot session initialization timed out and the pending SDK operation has not settled yet. Wait for cleanup or restart the shared Copilot runtime.',
          );
        }
        const retainWhileInitPending = !!entry.worker.hasPendingSessionInitialization?.();
        if (!retainWhileInitPending) {
          this.detachWorker(testChatId, entry);
          await entry.worker.shutdownAndWait();
          return true;
        }
        try {
          await entry.worker.shutdownAndWait();
        } catch (err) {
          if (isRpcControlTimeoutError(err) && entry.worker.hasPendingSessionInitialization?.()) {
            throw new TestChatLifecycleError(
              'TEST_CHAT_BUSY',
              'Test chat restart timed out while waiting for Copilot session initialization to settle. Wait for cleanup or restart the shared Copilot runtime.',
            );
          }
          throw err;
        } finally {
          if (entry.worker.hasPendingSessionInitialization?.()) {
            const wait = entry.worker.waitForPendingSessionInitialization?.();
            if (wait) {
              void wait.then(() => {
                if (this.workers.get(testChatId) === entry && !entry.worker.hasPendingSessionInitialization?.()) {
                  this.detachWorker(testChatId, entry);
                }
              });
            }
          } else if (this.workers.get(testChatId) === entry) {
            this.detachWorker(testChatId, entry);
          }
        }
        return true;
      },
    );
  }

  /** Permanent removal — caller deletes the DB rows; this just kills the
   *  in-memory worker. */
  shutdown(testChatId: string): boolean {
    const entry = this.workers.get(testChatId);
    if (!entry) return false;
    this.detachWorker(testChatId, entry);
    entry.worker.shutdown();
    return true;
  }

  /** Manually compact the live worker's SDK session for this test chat, if one
   *  is running. Returns null if there is no live worker (nothing to compact —
   *  caller maps that to 409). */
  async compact(testChatId: string): Promise<Awaited<ReturnType<ConversationWorker['compact']>> | null> {
    return this.lifecycle.runExclusive(
      testChatId,
      () => this.busyError(),
      async () => {
        const entry = this.workers.get(testChatId);
        if (!entry) return null;
        if (entry.worker.isBusy()) {
          throw new TestChatLifecycleError(
            'TEST_CHAT_BUSY',
            'Test chat is busy. Wait for the current activity to finish before compacting.',
          );
        }
        return entry.worker.compact();
      },
    );
  }

  /** Abort the in-flight turn of this test chat's worker (keeps the session
   *  alive). Returns false if there's no worker or no turn in flight. */
  async abortTurn(testChatId: string): Promise<boolean> {
    this.lifecycle.assertUnlocked(testChatId, () => this.busyError());
    const entry = this.workers.get(testChatId);
    if (!entry) return false;
    entry.worker.clearPendingQueue();
    return entry.worker.abortCurrentTurn();
  }

  /** Replace a test chat's Copilot/model session without deleting any web/DB
   *  history. Only allowed at an authoritative worker-idle boundary. */
  async startNewSession(testChatId: string): Promise<StartNewTestChatSessionResult> {
    return this.lifecycle.runExclusive(
      testChatId,
      () => this.busyError('A new Copilot session is already being started for this test chat.'),
      async () => {
        const initial = this.opts.testChats.get(testChatId);
        if (!initial) throw new Error(`unknown test chat ${testChatId}`);
        const entry = this.workers.get(testChatId);
        if (entry?.worker.isBusy()) {
          throw new TestChatLifecycleError(
            'TEST_CHAT_BUSY',
            'Test chat is busy. Wait for the current activity to finish before starting a new session.',
          );
        }
        const liveSessionId = entry?.worker.currentSessionId() ?? null;
        if (!initial.sdkSessionId && !entry?.worker.hasLiveSession()) {
          throw new TestChatLifecycleError(
            'NO_TEST_CHAT_SESSION',
            'This test chat does not have a Copilot session yet.',
          );
        }

        const previousSdkSessionId = initial.sdkSessionId ?? liveSessionId;
        const hadRunningWorker = !!entry;
        if (entry) {
          this.detachWorker(testChatId, entry);
          await entry.worker.shutdownAndWait();
        }

        const current = this.opts.testChats.get(testChatId);
        if (!current) throw new Error(`test chat ${testChatId} was deleted during session reset`);
        const boundaryEvent = this.opts.testChatEvents.appendNewSessionBoundary(
          testChatId,
          current.sdkSessionId ?? previousSdkSessionId,
        );
        try {
          this.opts.onEventAppended?.(testChatId, boundaryEvent);
        } catch (err) {
          this.flog.warn('new session boundary fan-out failed', {
            testChatId,
            err: (err as Error).message,
          });
        }
        try {
          this.opts.onSessionReset?.(testChatId);
        } catch (err) {
          this.flog.warn('SDK snapshot reset failed', {
            testChatId,
            err: (err as Error).message,
          });
        }
        return { previousSdkSessionId, hadRunningWorker, boundaryEvent };
      },
    );
  }

  isLifecycleOperationInProgress(testChatId: string): boolean {
    return this.lifecycle.isLocked(testChatId);
  }

  sessionLifecycle(testChatId: string): SessionLifecycleStatus {
    const row = this.opts.testChats.get(testChatId);
    const active = this.workers.get(testChatId);
    return {
      hasSession: !!row?.sdkSessionId || !!active?.worker.hasLiveSession(),
      hasWorker: !!active,
      idle: !this.lifecycle.isLocked(testChatId) && (!active || !active.worker.isBusy()),
    };
  }

  async activeAgent(testChatId: string): ReturnType<ConversationWorker['activeAgent']> {
    return this.workers.get(testChatId)?.worker.activeAgent();
  }

  shutdownAll(): number {
    const n = this.workers.size;
    for (const [testChatId, entry] of this.workers) {
      this.lifecycle.invalidate(testChatId);
      entry.worker.shutdown();
    }
    this.workers.clear();
    this.mono.clear();
    return n;
  }

  setSandboxOverride(sandbox: SandboxOverride | undefined): void {
    this.opts.sandboxOverride = sandbox;
  }

  async reloadIdleTestChats(): Promise<number> {
    let reloaded = 0;
    for (const [testChatId, entry] of [...this.workers.entries()]) {
      if (this.lifecycle.isLocked(testChatId) || entry.worker.isBusy()) continue;
      this.detachWorker(testChatId, entry);
      try { await entry.worker.shutdownAndWait(false, { allowRpcTimeout: true }); } catch { /* ignore */ }
      reloaded += 1;
    }
    return reloaded;
  }

  /** Detach all loaded idle test-chat workers while already holding the global maintenance lock. */
  async detachIdleTestChatsUnderGlobalLock(): Promise<number> {
    this.lifecycle.assertAllLocked();
    let reloaded = 0;
    for (const [testChatId, entry] of [...this.workers.entries()]) {
      if (entry.worker.isBusy()) continue;
      this.detachWorker(testChatId, entry);
      try { await entry.worker.shutdownAndWait(false, { allowRpcTimeout: true }); } catch { /* ignore */ }
      reloaded += 1;
    }
    return reloaded;
  }

  /** Reserve the test-chat global maintenance boundary while verifying no test chat has a busy turn. */
  async runWhileIdle<T>(action: () => Promise<T>, onBusy: () => Error): Promise<T> {
    try {
      return await this.withRuntimeRestart(async () => {
        for (const entry of this.workers.values()) {
          if (entry.worker.isBusy()) throw onBusy();
        }
        return action();
      });
    } catch (err) {
      if (err instanceof TestChatLifecycleError && err.code === 'TEST_CHAT_BUSY') {
        throw onBusy();
      }
      throw err;
    }
  }

  withRuntimeRestart<T>(action: () => Promise<T>, options?: RuntimeRestartLockOptions): Promise<T> {
    return this.lifecycle.runAllExclusive(
      () => this.busyError('Copilot or a test chat is already undergoing maintenance.'),
      action,
      options,
    );
  }

  async suspendWorkersForRestart(options?: { allowRpcTimeout?: boolean }): Promise<SuspendedWorkers> {
    this.lifecycle.assertAllLocked();
    if (options?.allowRpcTimeout) this.lifecycle.preemptTimedOutRestorations();
    const entries = [...this.workers.entries()];
    const sessions = entries.map(([id, entry]) => ({
      id, sessionId: this.opts.testChats.get(id)?.sdkSessionId ?? entry.worker.currentSessionId(),
    }));
    for (const [id, entry] of entries) {
      entry.worker.clearPendingQueue();
      if (options?.allowRpcTimeout || !entry.worker.hasPendingSessionInitialization?.()) {
        this.detachWorker(id, entry);
      }
    }
    await settleLifecycleOperations(entries.map(([id, entry]) => (async () => {
      try {
        await entry.worker.shutdownAndWait(false, options);
      } finally {
        const stillPendingInit = !options?.allowRpcTimeout && !!entry.worker.hasPendingSessionInitialization?.();
        if (stillPendingInit) {
          const wait = entry.worker.waitForPendingSessionInitialization?.();
          if (wait) {
            void wait.then(() => {
              if (this.workers.get(id) === entry && !entry.worker.hasPendingSessionInitialization?.()) {
                this.detachWorker(id, entry);
              }
            });
          }
        } else if (this.workers.get(id) === entry) {
          this.detachWorker(id, entry);
        }
      }
    })()));
    return {
      stopped: entries.length,
      resume: async () => {
        this.lifecycle.assertAllLocked();
        let resumed = 0;
        await this.lifecycle.waitForRestorations(sessions.map(async ({ id, sessionId }) => {
          const row = this.opts.testChats.get(id);
          if (!sessionId || !row || !this.opts.conversations.getEffective(row.baseConversationId)?.enabled) return;
          if (row.sdkSessionId !== sessionId) throw new Error('Test-chat session changed during Copilot restart.');
          const generation = this.lifecycle.nextGeneration(id);
          await this.lifecycle.restore(id, sessionId, () => {
            if (!this.lifecycle.isCurrent(id, generation))
              throw new Error('Test-chat restoration was superseded by worker shutdown.');
            return this.getOrSpawnWorker(id, { lifecycleLockHeld: true, preserveSdkModel: true })
              .warmUp(sessionId, { waitForInitialization: true });
          });
          resumed++;
        }));
        return resumed;
      },
    };
  }

  private detachWorker(testChatId: string, entry: Entry): void {
    this.mono.drop(testChatId);
    if (this.workers.get(testChatId) === entry) {
      this.workers.delete(testChatId);
    }
    this.lifecycle.invalidate(testChatId);
    this.log(`[test-chat] shutdownWorker ${testChatId}`);
  }

  private busyError(
    message = 'Test chat session maintenance is already in progress.',
  ): TestChatLifecycleError {
    return new TestChatLifecycleError('TEST_CHAT_BUSY', message);
  }

  private getOrSpawnWorker(testChatId: string, options?: { lifecycleLockHeld: true; preserveSdkModel: true }): ConversationWorker {
    if (!options?.lifecycleLockHeld) this.lifecycle.assertUnlocked(testChatId, () => this.busyError());
    const existing = this.workers.get(testChatId);
    if (existing) return existing.worker;

    const tcRow = this.opts.testChats.get(testChatId)!;
    const baseConv = this.opts.conversations.getEffective(tcRow.baseConversationId);
    if (!baseConv) {
      throw new Error(`base conversation ${tcRow.baseConversationId} no longer exists`);
    }

    const mainDef = loadEffectiveMainAgent('default', this.opts.mainOverrides?.getEffective('default'));

    const twinCtxPart = loadPart('twin-ctx');
    const accessControlPart = loadPart('access-control');
    const responseFormatPart = loadPart('response-format');
    const responseFormatEditPart = (this.opts.getMessageEditingEnabled?.() ?? false) ? loadPart('response-format-edit') : undefined;
    const scheduleToolsPart = loadPart('schedule-tools');

    const composeTestChatPrompt = (includeSoftContext: boolean) => composeMainPrompt({
      mainDef,
      subRegistry: [],
      botDisplayName: this.opts.botDisplayName,
      ownerUpn: this.opts.ownerUpn,
      ownerAadId: this.opts.ownerAadId,
      twinCtxPart,
      peerNetworkPart: (this.opts.getTwinPeerNetworkEnabled?.() ?? false)
        ? this.opts.getPeerNetworkPromptPart?.(baseConv.id) ?? loadPart('peer-network') : undefined,
      accessControlPart,
      responseFormatPart,
      responseFormatEditPart,
      suggestedActionsPart: (this.opts.getSuggestedActionsMode?.() ?? 'ai') === 'ai' && (baseConv.kind === 'personal' || baseConv.kind === 'groupChat' || baseConv.kind === 'channel')
        ? loadPart('suggested-actions') : undefined,
      scheduleToolsPart,
      botPersona: { text: includeSoftContext ? loadBotPersona(this.opts.botPersonaPath) : '' },
      customPrompt: { text: includeSoftContext ? loadCustomMainPrompt(this.opts.customMainPromptPath) : '' },
      hardContextOnly: !includeSoftContext,
      conversationContext: { conversationId: baseConv.id, text: baseConv.contextPrompt },
      currentConversation: currentConversationContext(this.opts.conversations.getEffective(baseConv.id) ?? baseConv, {
        botAppId: this.opts.botAppId, testChatId, runtimeUrls: this.opts.runtimeUrls,
        localHistory: this.opts.getLocalHistoryEnabled?.()
          ? this.opts.localHistory?.context(testChatConversationId(testChatId)) : undefined,
      }),
      workiqPart: loadPart('workiq'),
      consoleSettingsPart: loadPart('console-settings'),
      teamsCommandsPart: loadPart('teams-commands'),
      localHistoryPart: this.opts.localHistory && this.opts.getLocalHistoryEnabled?.() ? loadPart('local-history') : undefined,
    }).composed;
    const getSystemPrompt = () => composeTestChatPrompt(true);
    const getHardSystemPrompt = () => composeTestChatPrompt(false);
    const systemPrompt = getSystemPrompt();

    const synthConvId = testChatConversationId(testChatId);
    const tools = [
      ...buildConversationMemberTools({
        conversationId: synthConvId,
        getMembers: () => this.opts.members?.listForConversation(baseConv.id),
      }),
    ];
    let worker: ConversationWorker;
    tools.push(...buildConsoleSettingsTools({
      conversationId: synthConvId, configurationConversationId: baseConv.id,
      ownerAadId: this.opts.ownerAadId, readOnly: true,
      actor: () => {
        const actor = isCurrent() ? worker?.currentSingleOriginActor() : undefined;
        return actor ? { ...actor, aadId: this.opts.ownerAadId, source: 'test-chat' } : undefined;
      },
      sessionId: () => isCurrent() ? worker?.currentSessionId() ?? undefined : undefined,
      settings: () => this.consoleSettings,
    }));
    const getPeerTools = () => {
      const relay = this.opts.getRelay?.();
      if (!this.opts.getTwinPeerNetworkEnabled?.() || !relay) return [];
      const directoryConversationId = peerDirectoryConversationId(baseConv.id, baseConv.chatParentId);
      const input = {
        conversationId: baseConv.id,
        directoryConversationId,
        ownerAadId: this.opts.ownerAadId,
        relay,
        actor: () => ({ source: 'test-chat' }),
        getMentionTargets: () => this.opts.getPeerMentionTargets?.(directoryConversationId)
          ?? { peerBotsStatus: 'unavailable', peerBots: [] },
        readOnly: true,
      };
      return this.opts.getTwinPeerV2Enabled?.(baseConv.id) ? buildPeerV2Tools({
        ...input, peerId: baseConv.collaborationPeerId,
        self: this.opts.botAppId ? { botId: this.opts.botAppId,
          displayName: this.opts.botDisplayName ?? 'This Twin' } : undefined,
      }) : buildPeerTools(input);
    };
    const getHandbookTools = () => buildHandbookTools({
      conversationId: synthConvId,
      portalBaseUrl: this.opts.runtimeUrls?.relayPortalUrl,
    });
    // Test chats may inspect the base conversation's channel/post schedule
    // scopes, but mutations stay blocked so the sandbox cannot alter or fire
    // production schedules.
    tools.push(...buildScheduleTools({
      conversationId: baseConv.id,
      conversationKind: baseConv.kind,
      chatParentId: baseConv.chatParentId ?? undefined,
      conversations: this.opts.conversations,
      schedules: this.opts.schedules,
      readOnly: true,
      log: this.log,
    }));

    const mainFm = mainDef.frontmatter;
    const modelConfig = resolveConversationModelConfig(mainFm, baseConv);
    const workspaceDir = baseConv.workspaceDir ?? mainFm.workspaceDir;

    // Test chats inherit the base conversation's servers and tool selections.
    const resolvedSandbox = resolveSandboxPolicy(this.opts.sandboxOverride, {
      conversationId: baseConv.id,
      scopeId: this.opts.conversations.configScopeId(baseConv.id),
      dataDir: this.opts.dataDir,
    });
    const sandboxLocked = resolvedSandbox?.config.enabled === true;
    const enabledBuiltinMcp = sandboxLocked
      ? (baseConv.enabledBuiltinMcp ?? []).filter((id) => id !== WORKIQ_MCP_ID)
      : (baseConv.enabledBuiltinMcp ?? []);
    const mcp = resolveMcpServers(enabledBuiltinMcp, baseConv.enabledBuiltinMcpTools);
    if (mcp.ids.length > 0 || mcp.unknownIds.length > 0) {
      this.log(`[test-chat] mcp.builtin ${testChatId} ${JSON.stringify({
        injected: mcp.ids,
        ...(mcp.unknownIds.length > 0 ? { unknownIds: mcp.unknownIds } : {}),
      })}`);
    }
    const effectiveConfigDiscovery = sandboxLocked ? false : (mainFm.enableConfigDiscovery ?? false);
    const effectiveMcp = applyWorkiqMcpPolicy({
      workiqEnabled: !sandboxLocked && mcp.ids.includes(WORKIQ_MCP_ID),
      mcpServers: { ...mcp.servers },
    });
    const mcpServers = effectiveMcp.mcpServers;

    const generation = this.lifecycle.nextGeneration(testChatId);
    const isCurrent = () => this.lifecycle.isCurrent(testChatId, generation);
    const workerOptions: WorkerOptions = {
      conversationId: synthConvId,
      ownerAadId: this.opts.ownerAadId,
      sandbox: resolvedSandbox,
      systemPrompt,
      getSystemPrompt,
      getHardSystemPrompt,
      prepareInput: () => this.opts.getLocalHistoryEnabled?.()
        ? this.opts.localHistory?.files?.flush().then(() => undefined) : undefined,
      model: modelConfig.model,
      workspaceDir,
      agentName: baseConv.agentName ?? undefined,
      tools: [...tools, ...getPeerTools(), ...getHandbookTools()],
      getTools: () => [...tools, ...getPeerTools(), ...getHandbookTools()],
      availableTools: mainFm.availableTools,
      excludedTools: mainFm.excludedTools,
      enableConfigDiscovery: effectiveConfigDiscovery,
      mcpServers,
      builtinMcpIds: mcp.ids,
      prepareWorkiq: mcp.prepareWorkiq,
      disabledMcpServers: effectiveMcp.disabledMcpServers,
      copilotConnectorsEnabled: sandboxLocked ? false : baseConv.copilotConnectorsEnabled,
      skillDirectories: mergeSkillDirectories(BUILTIN_SKILLS_DIR, mainFm.skillDirectories),
      instructionDirectories: mainFm.instructionDirectories,
      disabledSkills: mainFm.disabledSkills,
      reasoningEffort: modelConfig.reasoningEffort,
      contextTier: modelConfig.contextTier,
      infiniteSessions: mainFm.infiniteSessions,
      includeSubAgentStreamingEvents: mainFm.includeSubAgentStreamingEvents,
      enableSessionTelemetry: mainFm.enableSessionTelemetry,
      configDir: mainFm.configDir,
      manageScheduleEnabled: mainFm.manageScheduleEnabled,
      agentMode: baseConv.agentMode ?? mainFm.agentMode,
      getMessageEditingEnabled: this.opts.getMessageEditingEnabled,
      resumeSessionId: tcRow.sdkSessionId ?? undefined,
      preserveSdkModel: options?.preserveSdkModel,
      onSessionId: (sid) => {
        if (!isCurrent()) {
          this.flog.warn('ignored stale worker session id', { testChatId, generation, sessionId: sid });
          return;
        }
        this.opts.testChats.setSdkSessionId(testChatId, sid);
      },
      onReply: async (text, _meta, delivery) => {
        if (!isCurrent()) {
          this.flog.warn('ignored stale worker reply', { testChatId, generation, textLen: text.length });
          return;
        }
        // The sandbox transcript has no Teams message to retract.
        if (delivery?.provisional) return;
        await this.appendBotReply(testChatId, text);
      },
      onTurnEnd: (_meta, aborted) => {
        if (!isCurrent()) return;
        this.lastUpdateActivityAt = Date.now();
        // Mirror production: deliver a held bare-prose final block on a normal
        // turn end; discard it on abort.
        this.mono.finish(
          testChatId,
          !!aborted,
          (heldRaw) => this.recordHeldProse(testChatId, heldRaw),
          () => this.log(`[test-chat ${testChatId}] held prose discarded (turn aborted)`),
        );
      },
      onTurnComplete: () => { this.lastUpdateActivityAt = Date.now(); },
      onSdkMessage: (event) => {
        if (!isCurrent()) return;
        try { this.opts.onSdkMessage?.(testChatId, event); } catch { /* ignore */ }
      },
      onSdkBackfill: (events) => {
        if (!isCurrent()) return;
        try { this.opts.onSdkBackfill?.(testChatId, events); } catch { /* ignore */ }
      },
      log: this.log,
      nativePermissions: this.opts.nativePermissions,
      nativeElicitations: this.opts.nativeElicitations,
      isTestChat: true,
    };
    worker = this.opts.createWorker?.(workerOptions)
      ?? new ConversationWorker(workerOptions);

    this.workers.set(testChatId, { worker, baseConversationId: baseConv.id });
    this.log(`[test-chat] spawned worker ${testChatId} (base=${baseConv.id}, resume=${tcRow.sdkSessionId ?? 'fresh'})`);
    return worker;
  }

  private resolveMessageAdmission(
    testChatId: string,
    baseConversationId: string,
    source: string,
  ): MessageAdmission {
    const effective = this.opts.conversations.getEffective(baseConversationId);
    const globalMode = this.opts.getGlobalMessageProcessingMode?.();
    const admission: MessageAdmission = {
      mode: resolveEffectiveMessageProcessingMode(
        globalMode,
        effective?.messageProcessingMode,
      ),
      classification: classifyLlmMessage(source),
      steeringProfile: resolveEffectiveSteeringProfile(globalMode, effective?.steeringProfile),
    };
    this.flog.info('[msg-flow] test-chat inbound classified', {
      testChatId,
      conversationId: testChatConversationId(testChatId),
      baseConversationId,
      effectiveConfigOwnerId: channelScopeId(baseConversationId) ?? baseConversationId,
      source,
      mode: admission.mode,
      classification: admission.classification,
      steeringProfile: admission.steeringProfile,
    });
    return admission;
  }

  private async appendBotReply(testChatId: string, text: string): Promise<void> {
    if (!text || text.trim().length === 0) {
      this.log(`[test-chat ${testChatId}] turn ended with no text`);
      return;
    }
    // Test chats also parse the envelope(s) so we can smoke-test envelope ops
    // without round-tripping through Teams. We don't actually send/edit
    // anything — we just record what WOULD have been sent. A single
    // assistant.message may carry more than one JSON envelope (e.g. text +
    // image back-to-back) — every valid one is recorded, in order, matching
    // production's delivery behavior.
    const messages = parseAssistantMessages(text, this.opts.getMessageEditingEnabled?.() ?? false);
    const monologueFilterEnabled = resolveMonologueFilterEnabled(this.opts.getMonologueFilterEnabled?.());

    // Last-block rule (mirror of orchestrator.handleAssistantMessage): feed the
    // block to the buffer, which flushes any prior held prose as filtered and
    // holds this one when it's a bare-prose candidate + the filter is on.
    const isProseCandidate =
      messages.length === 1 &&
      isFilteredByMonologueFilter(messages[0]!.parseMode, monologueFilterEnabled);
    const deliverNow = this.mono.ingest(
      testChatId,
      isProseCandidate,
      text,
      undefined,
      (heldRaw) => {
        if (isSubstantialInterim(heldRaw)) {
          this.recordHeldProse(testChatId, heldRaw);
        } else {
          this.recordFiltered(testChatId, heldRaw);
        }
      },
    );
    if (!deliverNow) return;

    for (const { envelope, parseMode } of messages) {
      this.recordDelivered(testChatId, envelope, parseMode);
    }
  }

  private recordHeldProse(testChatId: string, rawText: string): void {
    for (const { envelope, parseMode } of parseAssistantMessages(rawText, this.opts.getMessageEditingEnabled?.() ?? false)) {
      this.recordDelivered(testChatId, envelope, parseMode);
    }
  }

  /** Record a single parsed envelope as the test-chat event(s) it WOULD have
   *  sent. Shared by the immediate-delivery loop and the held-prose flush.
   *  A string `send` mirrors production: split at embedded markdown images and
   *  record one event per text / image part. */
  private recordDelivered(testChatId: string, envelope: Envelope, parseMode: string): void {
    let suggestions: string[] | undefined;
    if (envelope.type === 'send' && envelope.suggestions?.length && (this.opts.getSuggestedActionsMode?.() ?? 'ai') === 'ai') {
      const baseId = this.opts.testChats.get(testChatId)?.baseConversationId;
      const baseKind = baseId ? this.opts.conversations.getEffective(baseId)?.kind : undefined;
      if (baseKind === 'personal' || baseKind === 'groupChat' || baseKind === 'channel') suggestions = envelope.suggestions;
    }
    // String `send` → mirror production exactly (planMarkdownDelivery): MIXED
    // text+local-image fitting within MAX_MIXED_CARD_BYTES becomes ONE Adaptive
    // Card event; oversized mixed cards, text-only, and image-only content
    // record one event per ordered part (image-free content yields exactly one
    // text event, matching the legacy single send).
    if (envelope.type === 'send' && typeof envelope.content === 'string') {
      const plan = planMarkdownDelivery(envelope.content);
      if (plan.mode === 'card') {
        const raw: Record<string, unknown> = {
          from: 'test-chat worker', postedToTeams: false, parseMode, op: 'send',
          contentKind: 'card', activity: plan.activity,
        };
        if (envelope.ref) raw.ref = envelope.ref;
        this.appendBotEvent(testChatId, 'botPosted', plan.auditText!, raw);
        this.recordAttachmentActions(testChatId, envelope.suggestions, parseMode);
        return;
      }
      if (plan.mode === 'inline') {
        // Mixed text + hosted-URL image → ONE plain markdown message (mirrors
        // production opSend: a single text event carrying the inline `![](url)`).
        const raw: Record<string, unknown> = {
          from: 'test-chat worker', postedToTeams: false, parseMode, op: 'send',
          contentKind: 'text',
          ...(suggestions?.length ? { suggestions } : {}),
        };
        if (envelope.ref) raw.ref = envelope.ref;
        this.appendBotEvent(testChatId, 'botPosted', plan.md!, raw);
        return;
      }
      let first = true;
      let lastWasAttachment = false;
      for (const [index, part] of plan.parts.entries()) {
        const isLast = index === plan.parts.length - 1;
        const raw: Record<string, unknown> = { from: 'test-chat worker', postedToTeams: false, parseMode, op: 'send' };
        let visibleText: string;
        if (part.kind === 'image') {
          raw.contentKind = 'image';
          visibleText = imageMarkerText(part.image);
          try { raw.activity = buildImageAttachmentActivity(part.image); }
          catch (err) { raw.imageError = toPublicLocalImageError(err, part.image.path); }
          lastWasAttachment = !raw.imageError;
        } else {
          lastWasAttachment = false;
          visibleText = part.text;
          if (isLast && suggestions?.length) raw.suggestions = suggestions;
        }
        if (first && envelope.ref) raw.ref = envelope.ref;
        this.appendBotEvent(testChatId, 'botPosted', visibleText, raw);
        first = false;
      }
      if (lastWasAttachment) this.recordAttachmentActions(testChatId, envelope.suggestions, parseMode);
      return;
    }

    let visibleText: string;
    let kind: 'botPosted' | 'edit' | 'message' = 'botPosted';
    const raw: Record<string, unknown> = { from: 'test-chat worker', postedToTeams: false, parseMode, op: envelope.type };
    switch (envelope.type) {
      case 'send':
        // Card content (string content handled above).
        visibleText = contentToText(envelope.content);
        if (envelope.ref) raw.ref = envelope.ref;
        raw.contentKind = 'card';
        break;
      case 'edit':
        kind = 'edit';
        raw.ref = envelope.ref;
        raw.mode = envelope.mode;
        if (envelope.mode === 'full') {
          visibleText = contentToText(envelope.content);
        } else {
          visibleText = `[patch ref=${envelope.ref}] find="${envelope.find}" → "${envelope.replace}"`;
          raw.find = envelope.find;
          raw.replace = envelope.replace;
        }
        break;
      case 'silent':
        kind = 'message';
        visibleText = '[silent: agent chose not to respond]';
        break;
    }
    this.appendBotEvent(testChatId, kind, visibleText, raw);
    if (envelope.type === 'send') this.recordAttachmentActions(testChatId, envelope.suggestions, parseMode);
  }

  private recordAttachmentActions(testChatId: string, suggestions: string[] | undefined, parseMode: string): void {
    if (!this.opts.botAppId || !this.opts.botDisplayName) return;
    const baseId = this.opts.testChats.get(testChatId)?.baseConversationId;
    const baseKind = baseId ? this.opts.conversations.getEffective(baseId)?.kind : undefined;
    const actions = replySuggestedActions(baseKind, this.opts.getSuggestedActionsMode?.() ?? 'ai',
      { botAppId: this.opts.botAppId, displayName: this.opts.botDisplayName }, suggestions);
    if (!actions) return;
    this.appendBotEvent(testChatId, 'botPosted', SUGGESTED_ACTIONS_FOLLOWUP_TEXT, {
      from: 'test-chat worker', postedToTeams: false, parseMode, op: 'send', contentKind: 'text',
      activity: { type: 'message', text: SUGGESTED_ACTIONS_FOLLOWUP_TEXT, suggestedActions: actions },
    });
  }

  /** Low-level: append one bot event to a test chat + fan out the SSE notify. */
  private appendBotEvent(
    testChatId: string,
    kind: 'botPosted' | 'edit' | 'message',
    text: string,
    raw: Record<string, unknown>,
  ): void {
    const row = this.opts.testChatEvents.append({
      testChatId,
      source: 'bot',
      actorKind: 'bot',
      actorName: 'Twin',
      kind,
      text,
      raw,
    });
    this.opts.testChats.touchLastEvent(testChatId);
    try { this.opts.onEventAppended?.(testChatId, row); } catch { /* swallow */ }
  }

  /** Record an interstitial bare-prose block as a `botFiltered` event (dimmed
   *  "not sent to Teams" in the transcript), same as production's opFiltered. */
  private recordFiltered(testChatId: string, text: string): void {
    const filteredRow = this.opts.testChatEvents.append({
      testChatId,
      source: 'bot',
      actorKind: 'bot',
      actorName: 'Twin',
      kind: 'botFiltered',
      text,
      raw: { from: 'test-chat worker', postedToTeams: false, op: 'filtered', reason: 'monologue-filter', rawTextLen: text.length },
    });
    this.opts.testChats.touchLastEvent(testChatId);
    try { this.opts.onEventAppended?.(testChatId, filteredRow); } catch { /* swallow */ }
  }
}
