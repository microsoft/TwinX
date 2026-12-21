// Copyright (c) Microsoft Corporation.
// Licensed under the MIT License.

import type { SessionHooks, SessionEvent } from '@microsoft/copilot-sdk';
import { z } from 'zod';
import { getLogger } from '../log.js';
import type { ToolCaller } from './external-tool-gate.js';

const log = getLogger('native-schedule-origins');
export const NATIVE_SCHEDULE_SCENARIO = 'native-schedule';
const createArgs = z.object({ action: z.literal('create'), prompt: z.string() });
const idSchema = z.number().int().positive().max(Number.MAX_SAFE_INTEGER);
type PostToolInput = Parameters<NonNullable<SessionHooks['onPostToolUse']>>[0];
export interface NativeScheduleOrigin<T> {
  scheduleId: number;
  creationEventId: string;
  toolCallId: string;
  caller: T;
}
export type NativeScheduleInputOrigin<T> = Omit<NativeScheduleOrigin<T>, 'toolCallId'>;

export class NativeScheduleOrigins<T extends ToolCaller> {
  private readonly schedules = new Map<number, { eventId: string; prompt: string; origin?: string }>();
  private readonly pending = new Map<string, {
    sessionId: string; caller?: T; prompt: string; done: Promise<void>; resolve: () => void;
  }>();
  private epoch = 0;

  constructor(private readonly ports: {
    save(origin: NativeScheduleOrigin<T>): void;
    load(scheduleId: number, creationEventId: string): T | undefined;
    recordInput(event: Extract<SessionEvent, { type: 'user.message' }>, origin: NativeScheduleInputOrigin<T>): T;
    current(sessionId?: string): boolean;
  }) {}

  reset(): void {
    this.epoch++;
    for (const pending of this.pending.values()) pending.resolve();
    this.pending.clear();
    this.schedules.clear();
  }

  hasPendingCreation(): boolean {
    return this.pending.size > 0;
  }

  hasTrackedSchedules(): boolean {
    return this.schedules.size > 0;
  }

  observe(event: SessionEvent): void {
    if (event.agentId) return;
    if (event.type === 'session.schedule_created') {
      const id = idSchema.safeParse(event.data.id);
      if (!id.success || typeof event.data.prompt !== 'string') {
        log.warn('invalid native schedule creation event', { eventId: event.id, scheduleId: event.data.id });
        return;
      }
      this.schedules.set(id.data, { eventId: event.id, prompt: event.data.prompt, origin: event.data.origin });
    } else if (event.type === 'session.schedule_cancelled') {
      this.schedules.delete(event.data.id);
    } else if (event.type === 'tool.execution_complete') {
      this.settle(event.data.toolCallId);
    }
  }

  begin(sessionId: string, toolCallId: string, args: unknown, caller: T | undefined): void {
    const parsed = createArgs.safeParse(args);
    if (!parsed.success) return;
    if (!this.ports.current(sessionId)) throw new Error('Native timer creation has no current SDK session.');
    if (this.pending.has(toolCallId)) throw new Error('Native timer creation call was reused.');
    let resolve!: () => void;
    const done = new Promise<void>(settle => { resolve = settle; });
    this.pending.set(toolCallId, {
      sessionId, caller: caller && structuredClone(caller), prompt: parsed.data.prompt,
      done, resolve,
    });
  }

  finish(input: PostToolInput): void {
    const toolCallId = input.toolCallId;
    if (!toolCallId) return;
    const pending = this.pending.get(toolCallId);
    if (!pending) return;
    if (input.sessionId !== pending.sessionId) throw new Error('Native timer hook belongs to another SDK session.');
    try {
      if (!this.ports.current(input.sessionId) || input.agentId || input.toolName !== 'manage_schedule')
        throw new Error('Native timer creation belongs to an unavailable session.');
      if (input.toolResult.resultType !== 'success') return;
      const args = createArgs.parse(input.toolArgs);
      const match = /^Created schedule #([1-9]\d*)$/.exec(input.toolResult.sessionLog ?? '');
      const scheduleId = match && idSchema.parse(Number(match[1]));
      const schedule = scheduleId && this.schedules.get(scheduleId);
      // This is the native result's operation ID, not a model-written prompt label.
      if (!scheduleId || !schedule || schedule.origin !== 'model'
        || args.prompt !== pending.prompt || schedule.prompt !== pending.prompt)
        throw new Error('The native timer result does not match its creation event.');
      if (!pending.caller?.source) {
        log.warn('native timer created without a verified caller', { scheduleId, toolCallId: input.toolCallId });
        return;
      }
      this.ports.save({
        scheduleId, creationEventId: schedule.eventId, toolCallId,
        caller: pending.caller,
      });
      log.info('native timer caller recorded', { scheduleId, toolCallId: input.toolCallId,
        creationEventId: schedule.eventId, source: pending.caller.source });
    } finally { this.settle(toolCallId); }
  }

  async bindInput(event: Extract<SessionEvent, { type: 'user.message' }>): Promise<T | undefined> {
    const match = /^schedule-([1-9]\d*)$/.exec(event.data.source ?? '');
    if (!match || !event.data.messageId || event.agentId || event.checkpoint || event.data.isAutopilotContinuation)
      return undefined;
    const scheduleId = idSchema.parse(Number(match[1]));
    const epoch = this.epoch;
    while (this.pending.size > 0) {
      await Promise.race([...this.pending.values()].map(item => item.done));
      if (epoch !== this.epoch || !this.ports.current())
        throw new Error('Native timer input belongs to a previous session lifetime.');
    }
    if (!this.ports.current()) throw new Error('Native timer input belongs to an unavailable worker.');
    const schedule = this.schedules.get(scheduleId);
    const caller = schedule && this.ports.load(scheduleId, schedule.eventId);
    if (!schedule || !caller?.source) {
      log.warn('native timer input has no recorded creator', { scheduleId, inputId: event.data.messageId });
      return undefined;
    }
    const meta = this.ports.recordInput(event, {
      scheduleId, creationEventId: schedule.eventId, caller: structuredClone(caller),
    });
    log.info('native timer input bound to recorded creator', { scheduleId, inputId: event.data.messageId,
      creationEventId: schedule.eventId, source: meta.source });
    return meta;
  }

  private settle(toolCallId: string): void {
    const pending = this.pending.get(toolCallId);
    this.pending.delete(toolCallId);
    pending?.resolve();
  }
}
