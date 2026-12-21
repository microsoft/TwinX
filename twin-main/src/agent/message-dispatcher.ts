// Copyright (c) Microsoft Corporation.
// Licensed under the MIT License.

import type { MessageProcessingMode, SteeringProfile } from '../repo/conversations.js';
import { getLogger, type Logger } from '../log.js';

export type MessageClassification = 'normal' | 'deferred';

export interface MessageAdmission {
  mode: MessageProcessingMode;
  classification: MessageClassification;
  steeringProfile: SteeringProfile;
}

export interface DispatchedMessage<TMeta, TAttachment> {
  text: string;
  meta?: TMeta;
  attachments?: TAttachment[];
  admission: MessageAdmission;
  eventId?: string;
  coalesceKey?: string;
  receivedAtMs: number;
  enqueuedAtMs: number;
}

export interface ActiveTurnSnapshot<TMeta, TAttachment> {
  generation: number;
  opener: DispatchedMessage<TMeta, TAttachment>;
  consumedEventIds: string[];
}

export type MessageAdmissionKind = 'opener' | 'immediate';

interface DispatcherCallbacks<TMeta, TAttachment> {
  openTurn: (
    item: DispatchedMessage<TMeta, TAttachment>,
    generation: number,
  ) => void;
  sendImmediate?: (
    item: DispatchedMessage<TMeta, TAttachment>,
    generation: number | undefined,
  ) => void;
  onMessageAdmitted?: (
    item: DispatchedMessage<TMeta, TAttachment>,
    kind: MessageAdmissionKind,
    generation: number | undefined,
  ) => void;
  onMessageSuperseded?: (
    superseded: DispatchedMessage<TMeta, TAttachment>,
    replacement: DispatchedMessage<TMeta, TAttachment>,
  ) => void;
  onTurnComplete?: (consumedEventIds: string[]) => void;
}

export interface DispatcherPolicy<TMeta, TAttachment> {
  steeringBlockReason?: (
    opener: DispatchedMessage<TMeta, TAttachment> | undefined,
    incoming: DispatchedMessage<TMeta, TAttachment>,
  ) => string | undefined;
  canGuardedSteer?: (
    opener: DispatchedMessage<TMeta, TAttachment> | undefined,
    incoming: DispatchedMessage<TMeta, TAttachment>,
  ) => boolean;
}

interface ActiveTurnState<TMeta, TAttachment>
  extends ActiveTurnSnapshot<TMeta, TAttachment> {
  openerReady: boolean;
  /** Every message steered into this turn after the opener (open or guarded),
   *  kept even if later rejected so origin checks fail closed. */
  steered: Array<DispatchedMessage<TMeta, TAttachment>>;
}

/**
 * Per-conversation admission state. The dispatcher owns only Twin-admitted
 * (`pushUserTurn`) turns and their FIFO queue; the worker owns the Copilot
 * session and turn finalization.
 *
 * Copilot CLI native turns (background shell/subagent continuations, native
 * schedules, cross-session native messages, CLI-internal follow-ups, attended
 * terminal turns) are Copilot CLI internal behavior — Twin intentionally does
 * NOT manage, model, or synthesize them inside `ConversationMessageDispatcher`.
 * Instead, the worker exposes a read-only `externalBusy` signal so the
 * dispatcher gates non-steerable/sequential/deferred inputs in FIFO until CLI
 * returns idle, while still allowing eligible steering inputs (validated with
 * `opener = undefined`) to dispatch immediately.
 *
 * Sequential messages always use the FIFO. Normal steering-mode messages may
 * bypass it while an active Twin turn or externally busy CLI turn can accept
 * immediate input.
 */
export class ConversationMessageDispatcher<TMeta, TAttachment> {
  private readonly queue: Array<DispatchedMessage<TMeta, TAttachment>> = [];
  private active: ActiveTurnState<TMeta, TAttachment> | null = null;
  private finishing = false;
  private generation = 0;
  private closed = false;
  private readonly log: Logger;
  private externalBusy = false;

  setExternalBusy(busy: boolean): void {
    this.externalBusy = busy;
    if (!busy) this.drain();
  }

  constructor(
    private readonly conversationId: string,
    private readonly callbacks: DispatcherCallbacks<TMeta, TAttachment>,
    private readonly policy: DispatcherPolicy<TMeta, TAttachment> = {},
  ) {
    this.log = getLogger('message-dispatcher', { conversationId });
  }

  admit(item: DispatchedMessage<TMeta, TAttachment>): 'opened' | 'queued' | 'immediate' {
    if (this.closed) {
      throw new Error(`message dispatcher for ${this.conversationId} has been closed`);
    }
    this.log.info('[msg-flow] arrival', {
      eventId: item.eventId ?? null,
      mode: item.admission.mode,
      classification: item.admission.classification,
      active: this.active !== null,
      starting: this.active !== null && !this.active.openerReady,
      finishing: this.finishing,
      queueDepth: this.queue.length,
      textLen: item.text.length,
      attachmentCount: item.attachments?.length ?? 0,
    });
    if (this.active) {
      const blocked = this.steeringBlockReason(item);
      if (!blocked && !this.finishing && this.active.openerReady) {
        this.startImmediate(item, this.active.generation);
        return 'immediate';
      }
      this.enqueueItem(item);
      this.log.info('[msg-flow] queue enqueue', {
        eventId: item.eventId ?? null,
        mode: item.admission.mode,
        classification: item.admission.classification,
        generation: this.active.generation,
        steeringProfile: item.admission.steeringProfile,
        queueDepth: this.queue.length,
        reason: this.finishing
          ? 'boundary-finalizing'
          : blocked ?? 'session-starting',
      });
      return 'queued';
    }
    if (this.externalBusy) {
      const blocked = this.steeringBlockReason(item);
      if (!blocked && this.callbacks.sendImmediate) {
        this.startExternalImmediate(item);
        return 'immediate';
      }
      this.enqueueItem(item);
      this.log.info('[msg-flow] queue enqueue', {
        eventId: item.eventId ?? null,
        mode: item.admission.mode,
        classification: item.admission.classification,
        generation: null,
        externalBusy: true,
        steeringProfile: item.admission.steeringProfile,
        queueDepth: this.queue.length,
        reason: blocked ?? 'external-busy',
      });
      return 'queued';
    }
    this.open(item);
    return 'opened';
  }

  isActive(): boolean {
    return this.active !== null;
  }

  isFinishing(): boolean {
    return this.finishing;
  }

  queueDepth(): number {
    return this.queue.length;
  }

  currentItem(): DispatchedMessage<TMeta, TAttachment> | undefined {
    return this.active?.opener;
  }

  /** Messages steered into the active turn after its opener. */
  currentSteeredItems(): Array<DispatchedMessage<TMeta, TAttachment>> {
    return this.active ? [...this.active.steered] : [];
  }

  currentGeneration(): number | undefined {
    return this.active?.generation;
  }

  latestGeneration(): number {
    return this.generation;
  }

  currentConsumedEventIds(): string[] {
    return this.active ? [...this.active.consumedEventIds] : [];
  }

  canSendOpener(generation: number): boolean {
    return !this.closed
      && !!this.active
      && this.active.generation === generation
      && !this.finishing;
  }

  /** The opener has been accepted by the SDK. Flush every normal steering-mode
   * message that arrived during session creation/send into this same turn.
   * Deferred and sequential-mode entries remain in their original FIFO order. */
  markOpenerReady(generation: number): void {
    if (
      this.closed
      || !this.active
      || this.active.generation !== generation
      || this.finishing
    ) {
      this.log.warn('[msg-flow] ignored stale opener ack', {
        generation,
        activeGeneration: this.active?.generation ?? null,
        finishing: this.finishing,
        closed: this.closed,
      });
      return;
    }
    this.active.openerReady = true;
    const immediate: Array<DispatchedMessage<TMeta, TAttachment>> = [];
    const queued: Array<DispatchedMessage<TMeta, TAttachment>> = [];
    for (const item of this.queue) {
      if (this.shouldSteer(item)) immediate.push(item);
      else queued.push(item);
    }
    this.queue.length = 0;
    this.queue.push(...queued);
    this.log.info('[msg-flow] opener ready', {
      generation,
      flushImmediateCount: immediate.length,
      queueDepth: this.queue.length,
    });
    // Intentionally no await: rapid arrivals are handed to session.send
    // concurrently, with no Twin-level one-at-a-time admission throttle.
    for (const item of immediate) this.startImmediate(item, generation);
  }

  flushQueuedSteering(): void {
    if (this.closed || this.queue.length === 0) return;
    if (this.active) {
      if (this.active.openerReady && !this.finishing)
        this.markOpenerReady(this.active.generation);
      return;
    }
    if (!this.externalBusy || !this.callbacks.sendImmediate) return;
    const immediate: Array<DispatchedMessage<TMeta, TAttachment>> = [];
    const queued: Array<DispatchedMessage<TMeta, TAttachment>> = [];
    for (const item of this.queue) {
      if (this.shouldSteer(item)) immediate.push(item);
      else queued.push(item);
    }
    if (immediate.length === 0) return;
    this.queue.length = 0;
    this.queue.push(...queued);
    this.log.info('[msg-flow] external steering flush', {
      flushImmediateCount: immediate.length,
      queueDepth: this.queue.length,
    });
    for (const item of immediate) this.startExternalImmediate(item);
  }

  /** Roll back a rejected immediate message from the active turn. The worker
   * owns the SDK promise and calls this only for the current generation. */
  rejectImmediate(
    item: DispatchedMessage<TMeta, TAttachment>,
    generation: number,
  ): boolean {
    if (
      this.closed
      || !this.active
      || this.active.generation !== generation
      || this.finishing
    ) {
      return false;
    }
    if (item.eventId) {
      const index = this.active.consumedEventIds.indexOf(item.eventId);
      if (index >= 0) this.active.consumedEventIds.splice(index, 1);
    }
    this.log.warn('[msg-flow] immediate admission rejected', {
      eventId: item.eventId ?? null,
      generation,
      consumedEventIds: this.active.consumedEventIds,
    });
    return true;
  }

  beginFinalization(
    expectedGeneration?: number,
  ): ActiveTurnSnapshot<TMeta, TAttachment> | null {
    if (
      !this.active
      || this.finishing
      || (expectedGeneration !== undefined && this.active.generation !== expectedGeneration)
    ) {
      return null;
    }
    this.finishing = true;
    this.log.info('[msg-flow] finalization start', {
      generation: this.active.generation,
      consumedEventIds: this.active.consumedEventIds,
      queueDepth: this.queue.length,
    });
    return {
      ...this.active,
      consumedEventIds: [...this.active.consumedEventIds],
    };
  }

  completeFinalization(generation: number): boolean {
    if (!this.active || this.active.generation !== generation || !this.finishing) {
      this.log.warn('[msg-flow] ignored stale finalization', {
        generation,
        activeGeneration: this.active?.generation ?? null,
        active: this.active !== null,
        finishing: this.finishing,
      });
      return false;
    }
    const consumedEventIds = [...this.active.consumedEventIds];
    this.active = null;
    this.finishing = false;
    try {
      this.callbacks.onTurnComplete?.(consumedEventIds);
    } catch (err) {
      this.log.error('[msg-flow] onTurnComplete failed', {
        generation,
        consumedEventIds,
        err: (err as Error).stack ?? String(err),
      });
    }
    this.log.info('[msg-flow] finalization end', {
      generation,
      consumedEventIds,
      queueDepth: this.queue.length,
    });
    this.drain();
    return true;
  }

  clearQueued(): string[] {
    const ids = this.queue
      .map((item) => item.eventId)
      .filter((id): id is string => !!id);
    this.queue.length = 0;
    this.log.warn('[msg-flow] queue cleared', {
      eventIds: ids,
      queueDepth: 0,
      activeGeneration: this.active?.generation ?? null,
    });
    return ids;
  }

  removeQueued(eventId: string): boolean {
    const index = this.queue.findIndex((item) => item.eventId === eventId);
    if (index < 0) return false;
    this.queue.splice(index, 1);
    this.log.warn('[msg-flow] queued item canceled', {
      eventId,
      queueDepth: this.queue.length,
      activeGeneration: this.active?.generation ?? null,
    });
    return true;
  }

  takeQueuedGuardedCandidates(): Array<DispatchedMessage<TMeta, TAttachment>> {
    if (!this.active || this.finishing || !this.policy.canGuardedSteer) return [];
    const candidates: Array<DispatchedMessage<TMeta, TAttachment>> = [];
    const retained: Array<DispatchedMessage<TMeta, TAttachment>> = [];
    for (const item of this.queue) {
      if (
        item.admission.mode === 'steering'
        && item.admission.classification === 'normal'
        && item.admission.steeringProfile === 'guarded'
        && this.shouldSteer(item)
      ) {
        candidates.push(item);
      } else {
        retained.push(item);
      }
    }
    this.queue.length = 0;
    this.queue.push(...retained);
    return candidates;
  }

  close(): string[] {
    this.closed = true;
    const ids = this.clearQueued();
    if (this.active?.consumedEventIds.length) ids.push(...this.active.consumedEventIds);
    this.active = null;
    this.finishing = false;
    this.generation += 1;
    return Array.from(new Set(ids));
  }

  private enqueueItem(item: DispatchedMessage<TMeta, TAttachment>): void {
    const key = item.coalesceKey;
    const canCoalesce = !!key && !(item.attachments && item.attachments.length > 0);
    if (!canCoalesce) {
      this.queue.push(item);
      return;
    }
    const superseded: Array<DispatchedMessage<TMeta, TAttachment>> = [];
    for (let i = this.queue.length - 1; i >= 0; i -= 1) {
      const existing = this.queue[i]!;
      if (existing.coalesceKey === key && !(existing.attachments && existing.attachments.length > 0)) {
        superseded.unshift(...this.queue.splice(i, 1));
      }
    }
    this.queue.push(item);
    for (const old of superseded) {
      this.log.info('[msg-flow] queue coalesce', {
        coalesceKey: key,
        supersededEventId: old.eventId ?? null,
        replacementEventId: item.eventId ?? null,
        queueDepth: this.queue.length,
      });
      try {
        this.callbacks.onMessageSuperseded?.(old, item);
      } catch (err) {
        this.log.error('[msg-flow] superseded callback failed', {
          coalesceKey: key,
          supersededEventId: old.eventId ?? null,
          replacementEventId: item.eventId ?? null,
          err: (err as Error).stack ?? String(err),
        });
      }
    }
  }

  private open(item: DispatchedMessage<TMeta, TAttachment>): void {
    const generation = ++this.generation;
    this.active = {
      generation,
      opener: item,
      consumedEventIds: item.eventId ? [item.eventId] : [],
      openerReady: false,
      steered: [],
    };
    this.finishing = false;
    this.log.info('[msg-flow] turn start', {
      eventId: item.eventId ?? null,
      mode: item.admission.mode,
      classification: item.admission.classification,
      generation,
      queueDepth: this.queue.length,
    });
    try {
      this.callbacks.onMessageAdmitted?.(item, 'opener', generation);
    } catch (err) {
      this.log.error('[msg-flow] opener admission callback failed', {
        eventId: item.eventId ?? null,
        generation,
        err: (err as Error).stack ?? String(err),
      });
    }
    this.callbacks.openTurn(item, generation);
  }

  private drain(): void {
    if (this.closed || this.active || this.externalBusy || this.queue.length === 0) return;
    const next = this.queue.shift()!;
    this.log.info('[msg-flow] queue dequeue', {
      eventId: next.eventId ?? null,
      mode: next.admission.mode,
      classification: next.admission.classification,
      queueDepth: this.queue.length,
    });
    this.open(next);
  }

  private shouldSteer(item: DispatchedMessage<TMeta, TAttachment>): boolean {
    return this.steeringBlockReason(item) === undefined;
  }

  private steeringBlockReason(item: DispatchedMessage<TMeta, TAttachment>): string | undefined {
    if (item.admission.classification !== 'normal') return 'deferred-never-steers';
    if (item.admission.mode !== 'steering') return 'sequential-mode';
    const opener = this.active?.opener;
    const blocked = this.policy.steeringBlockReason?.(opener, item);
    if (blocked) return blocked;
    if ((item.admission.steeringProfile ?? 'open') === 'open') return undefined;
    if (!this.policy.canGuardedSteer?.(opener, item)) return 'guarded-participant';
    return undefined;
  }

  /** Forward an eligible steering input directly to the worker while Copilot CLI
   *  is natively active (`externalBusy` with no Twin dispatcher turn). */
  private startExternalImmediate(item: DispatchedMessage<TMeta, TAttachment>): void {
    if (this.closed || this.active || !this.externalBusy || !this.callbacks.sendImmediate) {
      this.enqueueItem(item);
      return;
    }
    try {
      this.callbacks.onMessageAdmitted?.(item, 'immediate', undefined);
    } catch (err) {
      this.log.error('[msg-flow] immediate admission callback failed', {
        eventId: item.eventId ?? null,
        generation: null,
        err: (err as Error).stack ?? String(err),
      });
    }
    try {
      this.callbacks.sendImmediate(item, undefined);
    } catch (error) {
      this.log.error('[msg-flow] immediate dispatch callback failed', {
        eventId: item.eventId ?? null,
        generation: null,
        err: error instanceof Error ? error.stack : String(error),
      });
    }
  }

  private startImmediate(
    item: DispatchedMessage<TMeta, TAttachment>,
    generation: number,
  ): void {
    if (
      this.closed
      || !this.active
      || this.active.generation !== generation
      || this.finishing
      || !this.callbacks.sendImmediate
    ) {
      this.enqueueItem(item);
      this.log.info('[msg-flow] immediate admission became queued', {
        eventId: item.eventId ?? null,
        generation,
        activeGeneration: this.active?.generation ?? null,
        finishing: this.finishing,
        queueDepth: this.queue.length,
      });
      return;
    }
    if (item.eventId && !this.active.consumedEventIds.includes(item.eventId)) {
      this.active.consumedEventIds.push(item.eventId);
    }
    this.active.steered.push(item);
    try {
      this.callbacks.onMessageAdmitted?.(item, 'immediate', generation);
    } catch (err) {
      this.log.error('[msg-flow] immediate admission callback failed', {
        eventId: item.eventId ?? null,
        generation,
        err: (err as Error).stack ?? String(err),
      });
    }

    try {
      this.callbacks.sendImmediate(item, generation);
    } catch (error) {
      this.rejectImmediate(item, generation);
      this.log.error('[msg-flow] immediate dispatch callback failed', {
        eventId: item.eventId ?? null,
        generation,
        err: error instanceof Error ? error.stack : String(error),
      });
    }
  }

}

/** LLM-driving ingress only. Track-2 paths bypass the dispatcher. */
export function classifyLlmMessage(source: string): MessageClassification {
  return source === 'teams' || source === 'web-ui' || source === 'test-chat'
    ? 'normal'
    : 'deferred';
}
