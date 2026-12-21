// Copyright (c) Microsoft Corporation.
// Licensed under the MIT License.

// Single-slot "last-block" buffer for the monologue filter, shared by every
// delivery surface (orchestrator + test chats) so the last-block policy lives
// in exactly one place.
//
// Why this exists: the model's bare-prose (no JSON envelope) output is treated
// as internal monologue and filtered — EXCEPT the turn's FINAL message, which
// must always be delivered even as plain text (long/rich answers commonly
// arrive with no envelope). We can't tell at emit time whether a bare-prose
// block is the last one, so we hold it and resolve its fate at the turn
// boundary:
//
//   - a LATER block arrives  → the held prose was interstitial → FILTER it.
//   - the turn ends normally  → the held prose was the final message → DELIVER.
//   - the turn is ABORTED     → the model's speech is unwanted → DISCARD.
//
// Only bare-prose CANDIDATES are ever buffered; envelope blocks are never held
// (they stream immediately, preserving progress-update latency). The buffer is
// deliberately single-slot per key: at most one prose block is pending at a
// time, because any new block flushes the previous one first.
//
// The buffer carries an opaque per-block payload `M` (e.g. the orchestrator's
// TurnMeta) back to the sinks untouched; it never inspects it. Delivery of the
// held block is left to the caller's sink so each surface keeps its own
// send/record path.

import { getLogger } from '../log.js';

const log = getLogger('monologue-buffer');

/** Shared P2 safety threshold. A flushed bare-prose block longer than this is
 * treated as a substantial deliverable in every surface/mode, never discarded.
 * Observed real answer: 3153 chars; correctly-filtered narration: 49/489. */
export const SUBSTANTIAL_INTERIM_CHARS = 1000;

export function isSubstantialInterim(text: string): boolean {
  return text.trim().length > SUBSTANTIAL_INTERIM_CHARS;
}

export class MonologueBuffer<M> {
  private held = new Map<string, { rawText: string; meta: M }>();
  private readonly instanceId = Math.random().toString(36).slice(2, 8);

  private trace(event: string, key: string, extra: Record<string, unknown> = {}): void {
    const held = this.held.get(key);
    log.info(event, {
      bufferId: this.instanceId, conversationId: key,
      heldNow: !!held, heldLen: held?.rawText.length ?? 0,
      ...extra,
    });
  }

  /**
   * Feed every incoming assistant block, in stream order. Because a new block
   * proves any previously-held prose was NOT the turn's final message, this
   * first flushes a held block through `onFilter` (interstitial monologue).
   *
   * @param isProseCandidate whether this block is a bare-prose monologue-filter
   *   candidate (single prose-fallback ParseResult AND the filter is enabled).
   * @param onHold optional sink fired when a prose candidate is HELD (i.e. right
   *   after any prior block was flushed). `auto-delete` uses it to POST the block
   *   to Teams immediately on arrival — so the first progress line no longer
   *   waits for a successor block — while still holding it for last-block
   *   resolution. `on`/`off` never pass it, so their behavior is unchanged.
   * @returns `true` if the CALLER should deliver this block now (it's an
   *   envelope block, or prose with the filter disabled); `false` if the block
   *   was a prose candidate and is now held for last-block resolution.
   */
  ingest(
    key: string,
    isProseCandidate: boolean,
    rawText: string,
    meta: M,
    onFilter: (rawText: string, meta: M) => void,
    onHold?: (rawText: string, meta: M) => void,
  ): boolean {
    this.trace('ingest:enter', key, { isProseCandidate, incomingLen: rawText.length });
    this.flushFiltered(key, onFilter);
    if (isProseCandidate) {
      this.held.set(key, { rawText, meta });
      this.trace('ingest:held', key, { incomingLen: rawText.length });
      // Fire AFTER the prior block was flushed, so a sink that posts-on-hold
      // (auto-delete's immediate interim) sees the correct ordering: the prior
      // block is already resolved as interstitial before this one is held.
      onHold?.(rawText, meta);
      return false;
    }
    return true;
  }

  /**
   * Resolve any block still held for `key` at the turn boundary. A normal turn
   * end delivers it as the final answer (`onDeliver`); an abort discards it
   * (`onDiscard`, optional). No-op when nothing is held.
   */
  finish(
    key: string,
    aborted: boolean,
    onDeliver: (rawText: string, meta: M) => void,
    onDiscard?: (rawText: string, meta: M) => void,
  ): void {
    const held = this.held.get(key);
    this.trace('finish:enter', key, { aborted, willDeliver: !!held && !aborted });
    if (!held) return;
    this.held.delete(key);
    if (aborted) {
      onDiscard?.(held.rawText, held.meta);
      return;
    }
    onDeliver(held.rawText, held.meta);
    this.trace('finish:dispatched', key, { len: held.rawText.length });
  }

  /** Drop any held block for `key` without routing it anywhere (e.g. on worker
   *  shutdown). Returns true if something was dropped. */
  drop(key: string): boolean {
    const had = this.held.has(key);
    this.trace('drop', key, { hadHeld: had, stack: new Error().stack?.split('\n').slice(2, 6).map((l) => l.trim()).join(' <- ') });
    return this.held.delete(key);
  }

  /** Drop every held block (e.g. on shutdown-all). */
  clear(): void {
    this.trace('clear', '(all)', {
      wiping: [...this.held.keys()],
      stack: new Error().stack?.split('\n').slice(2, 7).map((l) => l.trim()).join(' <- '),
    });
    this.held.clear();
  }

  private flushFiltered(key: string, onFilter: (rawText: string, meta: M) => void): void {
    const held = this.held.get(key);
    if (!held) return;
    this.trace('flushFiltered', key);
    this.held.delete(key);
    onFilter(held.rawText, held.meta);
  }
}
