// Schedule scanner — polls the schedules table every 30s for rows with
// next_fire_at <= now, fires each one through `fireSchedule`, advances
// next_fire_at. Startup skips overdue enabled occurrences instead of catching up.

import { CronExpressionParser } from 'cron-parser';
import type { Orchestrator } from '../agent/orchestrator.js';
import type { ConversationsRepo } from '../repo/conversations.js';
import { channelScopeId, isChannelScopeId, isChannelThread } from '../repo/conversations.js';
import { runScript, renderPromptTemplate, type ScriptResult } from './runner.js';
import type { SchedulesRepo, ScheduleRow, ScheduleStatus } from './repo.js';
import type { TestChatRegistry } from '../test-chats/registry.js';
import { getLogger, type Logger } from '../log.js';
import { toolExecutionSource } from '../agent/external-tool-gate.js';
import { assertScheduledScriptAuthorization, ScheduleAuthorizationError, type ScheduledAuthorizationStores } from './authorization.js';

const SCAN_INTERVAL_MS = 30_000;

// Per-process fire counter — disambiguates same-millisecond occurrence keys.
let fireSeq = 0;

/** The conversation a fire actually dispatches into, honoring `post_mode`.
 *  'new_post' on a channel routes to the bare channel-scope id
 *  (`…@thread.tacv2`, no `;messageid=`), which Teams renders as a brand-new
 *  thread root — so each fire is a fresh post. Every other mode (and any
 *  non-channel conversation) resolves to the bound conversation as-is.
 *  Chat 'new_thread' is prepared asynchronously by the scanner. */
export function scheduleFireTarget(row: Pick<ScheduleRow, 'conversationId' | 'postMode'>, kind?: string): string {
  if (row.postMode === 'new_post') {
    return channelScopeId(row.conversationId, kind) ?? row.conversationId;
  }
  return row.conversationId;
}

export interface ScheduleScannerOptions {
  schedules: SchedulesRepo;
  conversations: ConversationsRepo;
  orchestrator: Orchestrator;
  authorization?: Pick<ScheduledAuthorizationStores, 'events' | 'botAppId' | 'ownerAadId'>;
  /** Required to support firing a schedule into a test branch (sandbox).
   *  Production-only deployments may pass null. */
  testChatRegistry?: TestChatRegistry | null;
  log?: (line: string) => void;
}

export interface FireOptions {
  /** When set, dispatch the rendered prompt into this test chat (sandbox)
   *  instead of the production conv. Does NOT mark the schedule as fired —
   *  this is a manual sandbox run, not a real fire. */
  targetTestChatId?: string;
}

export class ScheduleScanner {
  lastUpdateActivityAt = Date.now();
  private activeFires = 0;
  private timer: NodeJS.Timeout | null = null;
  private running = false;
  private readonly log: (line: string) => void;
  private readonly flog: Logger;

  constructor(private readonly opts: ScheduleScannerOptions) {
    this.log = opts.log ?? ((line) => console.log(line));
    this.flog = getLogger('scheduler', { pid: process.pid });
  }

  start(): void {
    if (this.timer) return;
    // Initialize missing fire times and skip enabled occurrences missed before startup.
    this.bootstrapNextFire();
    // First scan is delayed so boot doesn't fire everything at once.
    this.timer = setInterval(() => { void this.tick(); }, SCAN_INTERVAL_MS);
    this.timer.unref();
    this.log(`[schedule] scanner started (interval ${SCAN_INTERVAL_MS / 1000}s)`);
  }

  stop(): void {
    if (this.timer) clearInterval(this.timer);
    this.timer = null;
  }

  isBusy(): boolean { return this.running || this.activeFires > 0; }

  private assertScriptAuthorization(row: ScheduleRow): void {
    if (!row.authorizationSource) return;
    if (!this.opts.authorization) throw new ScheduleAuthorizationError('The script authorization store is unavailable.');
    assertScheduledScriptAuthorization({ ...this.opts.authorization,
      schedules: this.opts.schedules, conversations: this.opts.conversations }, row);
  }

  /** Run a schedule right now, regardless of `enabled` or `next_fire_at`.
   *  Pass `targetTestChatId` to dispatch into a test branch instead of
   *  production. The schedule's last_fired_at / next_fire_at are NOT updated
   *  in the sandbox case — sandbox runs are off the cron timeline. */
  async fireNow(
    scheduleId: string,
    fireOpts: FireOptions = {},
  ): Promise<{ status: ScheduleStatus; result: ScriptResult | null }> {
    const row = this.opts.schedules.get(scheduleId);
    if (!row) throw new Error(`schedule ${scheduleId} not found`);
    this.activeFires++;
    this.lastUpdateActivityAt = Date.now();
    try { return await this.fireSchedule(row, /* advance */ false, fireOpts); }
    finally { this.activeFires--; this.lastUpdateActivityAt = Date.now(); }
  }

  private bootstrapNextFire(): void {
    const now = Date.now();
    for (const row of this.opts.schedules.list()) {
      if (row.nextFireAt !== null && (row.enabled === 0 || row.nextFireAt > now)) continue;
      try {
        const next = computeNext(row.cron, now);
        this.opts.schedules.update(row.id, { nextFireAt: next });
      } catch (err) {
        this.log(`[schedule] bootstrap: bad cron "${row.cron}" on ${row.id}: ${(err as Error).message}`);
      }
    }
  }

  private async tick(): Promise<void> {
    if (this.running) return; // Skip if previous tick still in flight.
    this.running = true;
    let firedWork = false;
    try {
      const now = Date.now();
      const due = this.opts.schedules.due(now);
      if (due.length === 0) return;
      firedWork = true;
      this.lastUpdateActivityAt = now;
      this.log(`[schedule] ${due.length} schedule(s) due`);
      this.flog.info('tick: due rows', { count: due.length, now: new Date(now).toISOString() });
      for (const row of due) {
        // Observation: how recently did this row last fire? Pure diagnostic
        // for the 2026-05-29 dual-process race where two twin instances
        // independently fired the same scheduleId within ~15-20s. The
        // `due()` SELECT is not row-locked and the gap between SELECT and
        // `recordFire`'s UPDATE is the race window. If we see two fires
        // from the SAME process within one tick interval, something
        // is wrong with our own loop (shouldn't happen — the `running`
        // guard prevents reentrant ticks). If we see this row's
        // last_fired_at jump forward AFTER our SELECT but BEFORE our
        // own recordFire, another writer raced us.
        const sinceLastFireMs = row.lastFiredAt !== null ? now - row.lastFiredAt : null;
        this.flog.info('tick: about to fire', {
          scheduleId: row.id,
          displayName: row.displayName,
          cron: row.cron,
          conversationId: row.conversationId,
          nextFireAt: row.nextFireAt !== null ? new Date(row.nextFireAt).toISOString() : null,
          lastFiredAt: row.lastFiredAt !== null ? new Date(row.lastFiredAt).toISOString() : null,
          sinceLastFireMs,
        });
        if (sinceLastFireMs !== null && sinceLastFireMs < SCAN_INTERVAL_MS) {
          this.flog.warn('tick: firing again within < one scan interval — possible duplicate-process race', {
            scheduleId: row.id,
            displayName: row.displayName,
            sinceLastFireMs,
            scanIntervalMs: SCAN_INTERVAL_MS,
          });
        }
        try {
          await this.fireSchedule(row, /* advance */ true);
          // Read-back: after our own fireSchedule completes, does the
          // row's last_fired_at match the firedAt we just stamped? If
          // it's later than what we wrote, ANOTHER process recorded a
          // fire after us — that's the proof-positive of dual-process
          // racing.
          const after = this.opts.schedules.get(row.id);
          if (after && after.lastFiredAt !== null && row.lastFiredAt !== null && after.lastFiredAt - now > 1000) {
            this.flog.warn('tick: lastFiredAt advanced past our own write — another writer is racing', {
              scheduleId: row.id,
              ourFireAt: new Date(now).toISOString(),
              observedLastFiredAt: new Date(after.lastFiredAt).toISOString(),
              deltaMs: after.lastFiredAt - now,
            });
          }
        } catch (err) {
          this.log(`[schedule] ${row.id} threw during fire: ${(err as Error).message}`);
          this.flog.error('tick: fireSchedule threw', { scheduleId: row.id, err: (err as Error).message });
        }
      }
    } finally {
      this.running = false;
      if (firedWork) this.lastUpdateActivityAt = Date.now();
    }
  }

  private async fireSchedule(
    row: ScheduleRow,
    advance: boolean,
    fireOpts: FireOptions = {},
  ): Promise<{ status: ScheduleStatus; result: ScriptResult | null }> {
    const firedAt = Date.now();
    const targetTestChatId = fireOpts.targetTestChatId;
    if (targetTestChatId && !this.opts.testChatRegistry) {
      throw new Error('cannot fire into test chat — scanner was constructed without testChatRegistry');
    }

    // Sandbox fires don't touch the schedule's lastFiredAt/nextFireAt or the
    // recorded status — they're off the cron timeline.
    const recordFire = targetTestChatId
      ? (_patch: Parameters<SchedulesRepo['recordFire']>[1]) => { /* sandbox: skip */ }
      : (patch: Parameters<SchedulesRepo['recordFire']>[1]) => this.opts.schedules.recordFire(row.id, patch);

    // Step 1: advance next_fire_at FIRST (only when this is a scheduled tick
    // — manual test-now keeps the original schedule on track).
    let nextFireAt: number | null = row.nextFireAt;
    if (advance) {
      try {
        nextFireAt = computeNext(row.cron, firedAt + 1000);
      } catch (err) {
        recordFire({
          firedAt,
          nextFireAt: row.nextFireAt,
          status: 'error',
          error: `bad cron: ${(err as Error).message}`,
        });
        return { status: 'error', result: null };
      }
      this.opts.schedules.update(row.id, { nextFireAt });
    }

    // Step 2: run the script if defined.
    let scriptResult: ScriptResult | null = null;
    if (row.script && row.script.trim().length > 0) {
      try {
        this.assertScriptAuthorization(row);
        scriptResult = await runScript(row);
      } catch (err) {
        const failure = err instanceof ScheduleAuthorizationError ? 'script authorization failed' : 'script setup failed';
        this.flog.error(failure, { scheduleId: row.id, conversationId: row.conversationId,
          error: err instanceof Error ? err.stack : String(err) });
        recordFire({
          firedAt,
          nextFireAt,
          status: 'error',
          error: `${failure}: ${(err as Error).message}`,
        });
        return { status: 'error', result: null };
      }
      const failed = scriptResult.exitCode !== 0 || scriptResult.error;
      if (failed && row.skipIfFailed === 1) {
        this.log(`[schedule] ${row.id} skipped — script failed exit=${scriptResult.exitCode}`);
        recordFire({
          firedAt,
          nextFireAt,
          status: 'skipped_failed',
          output: scriptResult.stdout,
          error: scriptResult.error ?? scriptResult.stderr,
        });
        return { status: 'skipped_failed', result: scriptResult };
      }
      if (!failed && scriptResult.stdout.trim().length === 0 && row.skipIfEmpty === 1) {
        this.log(`[schedule] ${row.id} skipped — script output empty`);
        recordFire({
          firedAt,
          nextFireAt,
          status: 'skipped_no_output',
          output: '',
        });
        return { status: 'skipped_no_output', result: scriptResult };
      }
    }

    // Step 3: render prompt template + dispatch.
    const promptBody = renderPromptTemplate(row.prompt, row, scriptResult, firedAt);

    try {
      if (scriptResult) this.assertScriptAuthorization(row);
      if (targetTestChatId) {
        // Sandbox path — into the test branch via TestChatRegistry.
        this.opts.testChatRegistry!.pushScheduledTurn(targetTestChatId, promptBody, {
          scheduleId: row.id,
          scheduleName: row.displayName ?? row.id,
        });
      } else {
        // Production path — into the target conversation worker via
        // orchestrator. `scheduleFireTarget` honors post_mode: a 'new_post'
        // channel schedule routes to the bare channel-scope id. Chat
        // 'new_thread' prepares a bound child; other modes keep their target.
        const owner = this.opts.conversations.get(row.conversationId);
        let targetId = scheduleFireTarget(row, owner?.kind);
        let conv = this.opts.conversations.get(targetId);
        if (row.postMode === 'new_thread') {
          if (!owner || owner.chatParentId != null || (owner.kind !== 'personal' && owner.kind !== 'groupChat')) {
            throw new Error('A new-thread schedule must be bound to a personal or group chat main.');
          }
          conv = await this.opts.orchestrator.prepareScheduledChatThread(
            owner.id, row.displayName ?? row.id,
          );
          targetId = conv.id;
        }
        const relatedThread = conv?.serviceUrl.trim()
          ? null
          : this.opts.conversations.listThreads(targetId).find((thread) => thread.serviceUrl.trim().length > 0);
        const resolved = conv?.serviceUrl.trim()
          ? conv
          : relatedThread
            ? { ...relatedThread, id: targetId, kind: 'channel' as const }
            : null;
        if (!resolved) {
          this.flog.warn('fire target unresolved; running turn without Teams delivery', {
            scheduleId: row.id,
            conversationId: row.conversationId,
            targetId,
            postMode: row.postMode,
          });
        }
        // Does THIS fire land as a brand-new channel post? Decided by the
        // resolved fire target, not the raw post_mode — same predicate the UI's
        // `firesAsNewPost` badge uses — because a channel-ROOT-bound schedule
        // posts anew on every fire whatever its post_mode says ('default',
        // 'current_channel', …), not just 'new_post'. When it does, correlate
        // every message of this fire (incl. sub-agent pushes it spawns) onto the
        // one post its first send opens. The key is derived from the fire's own
        // identity; the seq suffix keeps two fires landing in the SAME
        // millisecond (back-to-back manual fires) separate.
        const targetIsChannelScope =
          !isChannelThread(targetId, resolved?.kind) &&
          (resolved?.kind === 'channel' || isChannelScopeId(targetId, resolved?.kind));
        // Durable BEFORE the dispatch: every message of this fire resolves through the row, restart included.
        const occurrenceId = targetIsChannelScope ? `${row.id}:${firedAt}.${++fireSeq}` : undefined;
        if (occurrenceId) this.opts.schedules.createOccurrence(occurrenceId, row.id, targetId);
        if (!toolExecutionSource(row.toolCaller ?? undefined)) this.flog.warn('schedule tool caller is unproven; caller-dependent tool policy requires content reauthorization', {
          scheduleId: row.id, conversationId: row.conversationId,
        });
        await this.opts.orchestrator.handle({
          conversationId: targetId,
          serviceUrl: resolved?.serviceUrl ?? '',
          tenantId: resolved?.tenantId ?? undefined,
          kind: targetIsChannelScope ? 'channel' : (resolved?.kind ?? 'unknown'),
          text: promptBody,
          provenanceSource: 'schedule',
          eventSource: 'schedule',
          actorName: `Schedule: ${row.displayName ?? row.id}`,
          scheduleId: row.id,
          scenario: scriptResult ? 'scripted-cron' : 'pure-cron',
          occurrenceId,
          executionSource: toolExecutionSource(row.toolCaller ?? undefined),
          actorAadId: row.toolCaller?.actorAadId,
          actorBotId: row.toolCaller?.actorBotId,
          scheduleAuthorization: row.authorizationSource ?? undefined,
        });
      }
    } catch (err) {
      recordFire({
        firedAt,
        nextFireAt,
        status: 'error',
        output: scriptResult?.stdout,
        error: `dispatch failed: ${(err as Error).message}`,
      });
      return { status: 'error', result: scriptResult };
    }

    recordFire({
      firedAt,
      nextFireAt,
      status: 'fired',
      output: scriptResult?.stdout,
    });
    this.log(`[schedule] ${row.id} fired ${targetTestChatId ? `(sandbox → ${targetTestChatId})` : (scriptResult ? `(scripted, ${scriptResult.durationMs}ms)` : '(pure cron)')}`);
    return { status: 'fired', result: scriptResult };
  }
}

export function computeNext(cron: string, fromTs: number): number {
  const interval = CronExpressionParser.parse(cron, { currentDate: new Date(fromTs) });
  return interval.next().getTime();
}
