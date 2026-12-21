// Copyright (c) Microsoft Corporation.
// Licensed under the MIT License.

import { createHash } from 'node:crypto';
import { z } from 'zod';
import { authorizationSnapshot, isOwnerAuthorizationMessage } from '../agent/authorization-records.js';
import type { EventsRepo, EventRow } from '../repo/events.js';
import { channelScopeId, isChannelScopeId } from '../teams-channel-id.js';
import type { SchedulesRepo, ScheduleRow, ScheduleUpsertInput } from './repo.js';
import { scheduleFireTarget } from './scanner.js';
import { chatScheduleMain, sameChatScheduleScope, type ScheduleConversations } from './scope.js';

export const ScheduleAuthorizationSource = z.object({
  eventId: z.string().min(1),
  botAppId: z.string().min(1),
  ownerAadId: z.string().min(1),
  sourceVersion: z.string().regex(/^[a-f0-9]{64}$/),
  taskVersion: z.string().regex(/^[a-f0-9]{64}$/),
}).strict();
export type ScheduleAuthorizationSource = z.infer<typeof ScheduleAuthorizationSource>;

export class ScheduleAuthorizationError extends Error {
  constructor(message: string, readonly code: 'AUTHORIZATION_SOURCE_REQUIRED' | 'AUTHORIZATION_BINDING_UNSUPPORTED'
    = 'AUTHORIZATION_SOURCE_REQUIRED') {
    super(message);
  }
}

const sourceVersion = (source: EventRow): string => createHash('sha256')
  .update(JSON.stringify([source.text, source.ts, source.kind])).digest('hex');

export type ScheduleAuthorizationTask = Pick<ScheduleUpsertInput,
  'id' | 'conversationId' | 'prompt' | 'postMode' | 'scriptRunner' | 'scriptShell' | 'scriptTimeoutMs'>
  & Pick<Partial<ScheduleRow>, 'agentId' | 'displayName' | 'script' | 'scriptCwd'>
  & { skipIfEmpty?: boolean | 0 | 1; skipIfFailed?: boolean | 0 | 1 };

export function scheduleAuthorizationTaskVersion(row: ScheduleAuthorizationTask): string {
  return createHash('sha256').update(JSON.stringify([
    row.id, row.conversationId, row.agentId ?? null, row.displayName ?? null, row.prompt, row.postMode ?? 'default',
    row.script ?? '', row.scriptRunner ?? 'local', row.scriptCwd ?? '', row.scriptShell ?? 'pwsh',
    row.scriptTimeoutMs ?? 30_000, row.skipIfEmpty !== false && row.skipIfEmpty !== 0,
    row.skipIfFailed !== false && row.skipIfFailed !== 0,
  ])).digest('hex');
}

function scheduleAuthorizationDestinations(
  row: Pick<ScheduleAuthorizationTask, 'conversationId' | 'postMode'>,
  conversations?: ScheduleConversations,
) {
  const kind = conversations?.get(row.conversationId)?.kind;
  const channel = channelScopeId(row.conversationId, kind ?? 'channel') ?? row.conversationId;
  const channelDestination = row.postMode !== 'new_thread' && isChannelScopeId(channel, kind) && scheduleFireTarget(
    { conversationId: row.conversationId, postMode: row.postMode ?? 'default' }, kind ?? 'channel') === channel;
  const chatDestination = row.postMode === 'new_thread'
    && chatScheduleMain(conversations, row.conversationId)?.id === row.conversationId;
  return { channel, channelDestination, chatDestination };
}

export function supportsScheduleAuthorizationSource(
  row: Pick<ScheduleAuthorizationTask, 'conversationId' | 'postMode' | 'script'>,
  conversations?: ScheduleConversations,
): boolean {
  const { channelDestination, chatDestination } = scheduleAuthorizationDestinations(row, conversations);
  return channelDestination || (chatDestination && !row.script?.trim());
}

export function isCurrentConversationUnboundSchedule(
  stores: Pick<ScheduledAuthorizationStores, 'schedules' | 'conversations'>,
  conversationId: string,
  scheduleId: string,
): boolean {
  const row = stores.schedules.get(scheduleId);
  if (!row || row.authorizationSource || row.postMode !== 'default' || row.conversationId !== conversationId) {
    return false;
  }
  const kind = stores.conversations?.get(row.conversationId)?.kind;
  return !supportsScheduleAuthorizationSource(row, stores.conversations)
    && scheduleFireTarget(row, kind) === conversationId;
}

export function captureScheduleAuthorizationSource(
  events: EventsRepo, botAppId: string | undefined, ownerAadId: string,
  currentEventId: string | undefined, row: ScheduleAuthorizationTask, sourceEventId?: string,
  conversations?: ScheduleConversations,
): ScheduleAuthorizationSource | null {
  const actor = currentEventId ? events.get(currentEventId) : undefined;
  const source = sourceEventId ? events.get(sourceEventId) : actor;
  const { channel, channelDestination, chatDestination } = scheduleAuthorizationDestinations(row, conversations);
  if (sourceEventId && !channelDestination && !chatDestination) {
    throw new ScheduleAuthorizationError(
      'Optional Owner-source binding supports only channel new-post or chat new-thread delivery. '
      + 'Reply/current-thread tasks do not support or require it; omit authorizationSourceEventId without changing the destination. '
      + 'No schedule was created or changed by this failed operation.',
      'AUTHORIZATION_BINDING_UNSUPPORTED');
  }
  const channelTask = channelDestination
    && (actor && (channelScopeId(actor.conversationId, 'channel') ?? actor.conversationId) === channel)
    && (source && (channelScopeId(source.conversationId, 'channel') ?? source.conversationId) === channel);
  const chatTask = chatDestination
    && actor && sameChatScheduleScope(conversations, actor.conversationId, row.conversationId)
    && source && sameChatScheduleScope(conversations, source.conversationId, row.conversationId);
  const valid = botAppId && row.id
    && isOwnerAuthorizationMessage(actor, ownerAadId)
    && isOwnerAuthorizationMessage(source, ownerAadId)
    && (channelTask || chatTask && !row.script?.trim());
  if (!valid) {
    if (sourceEventId) throw new ScheduleAuthorizationError(
      'Bind a channel new-post or pure-model chat new-thread task to an original message from this bot Owner in the same channel or Teams chat.');
    return null;
  }
  return { eventId: source.id, botAppId: botAppId.toLowerCase(), ownerAadId: ownerAadId.toLowerCase(),
    sourceVersion: sourceVersion(source), taskVersion: scheduleAuthorizationTaskVersion(row) };
}

export interface ScheduledAuthorizationContext {
  scheduleId: string;
  reference: ScheduleAuthorizationSource;
  source: EventRow;
}

export interface ScheduledAuthorizationStores {
  events: EventsRepo;
  schedules: SchedulesRepo;
  botAppId?: string;
  ownerAadId: string;
  conversations?: ScheduleConversations;
}

export function scheduledAuthorizationContext(
  stores: ScheduledAuthorizationStores, conversationId: string, targetScheduleId?: string, inputEventId?: string,
): ScheduledAuthorizationContext | undefined {
  const input = inputEventId ? stores.events.get(inputEventId)
    : stores.events.scheduledAuthorizationInput?.(conversationId);
  if (targetScheduleId) {
    const row = stores.schedules.get(targetScheduleId);
    const source = row?.authorizationSource ? stores.events.get(row.authorizationSource.eventId) : undefined;
    if (source?.conversationId === conversationId && row) {
      return validateScheduledAuthorization(stores, row, conversationId);
    }
  }
  if (!input) return undefined;
  if (input.source !== 'schedule' || input.actorKind !== 'system' || input.conversationId !== conversationId) return undefined;
  const raw = JSON.parse(input.rawJson).event;
  if (raw?.scheduleAuthorization === undefined || raw?.scheduleAuthorization === null) return undefined;
  const metadata = z.object({
    scheduleId: z.string().min(1), scheduleAuthorization: ScheduleAuthorizationSource,
  }).parse(raw);
  if (targetScheduleId && targetScheduleId !== metadata.scheduleId) {
    throw new ScheduleAuthorizationError('The requested task is not bound to this source or output conversation.');
  }
  const row = stores.schedules.get(metadata.scheduleId);
  if (!row) throw new ScheduleAuthorizationError('The scheduled task no longer exists.');
  return validateScheduledAuthorization(stores, row, conversationId, metadata.scheduleAuthorization);
}

export function validateScheduledAuthorization(
  stores: ScheduledAuthorizationStores, row: ScheduleRow, conversationId: string,
  expected?: ScheduleAuthorizationSource,
): ScheduledAuthorizationContext {
  const reference = row.authorizationSource;
  const source = reference ? stores.events.get(reference.eventId) : undefined;
  const target = channelScopeId(conversationId, 'channel') ?? conversationId;
  const sameChannel = row.postMode !== 'new_thread' && isChannelScopeId(target)
    && source && (channelScopeId(source.conversationId, 'channel') ?? source.conversationId) === target
    && scheduleFireTarget(row, 'channel') === target;
  const sameChat = row.postMode === 'new_thread'
    && chatScheduleMain(stores.conversations, row.conversationId)?.id === row.conversationId
    && sameChatScheduleScope(stores.conversations, conversationId, row.conversationId)
    && source && sameChatScheduleScope(stores.conversations, source.conversationId, row.conversationId);
  if (!reference || reference.botAppId.toLowerCase() !== stores.botAppId?.toLowerCase()
    || reference.ownerAadId.toLowerCase() !== stores.ownerAadId.toLowerCase()
    || reference.taskVersion !== scheduleAuthorizationTaskVersion(row)
    || expected && JSON.stringify(reference) !== JSON.stringify(expected)
    || !isOwnerAuthorizationMessage(source, stores.ownerAadId)
    || reference.sourceVersion !== sourceVersion(source)
    || !(sameChannel || sameChat && !row.script?.trim())) {
    throw new ScheduleAuthorizationError('The scheduled task or its original Owner source changed or is unavailable.');
  }
  return { scheduleId: row.id, reference, source };
}

export function assertScheduledScriptAuthorization(stores: ScheduledAuthorizationStores, row: ScheduleRow): void {
  const current = stores.schedules.get(row.id);
  if (!current) throw new ScheduleAuthorizationError('The scheduled task no longer exists.');
  const context = validateScheduledAuthorization(stores, current, scheduleFireTarget(row, 'channel'),
    row.authorizationSource ?? undefined);
  const { records } = authorizationSnapshot(stores.events, context.source.conversationId, stores.ownerAadId);
  // Do not interpret changed permission inside the shell or revive it after a source edit.
  if (records.some(record => record.sourceKind !== 'owner-config' && record.kind !== 'grant'
    && (!record.scheduleId || record.scheduleId === row.id)
    && record.sourceEventId !== context.source.id && record.sourceTs >= context.source.ts)) {
    throw new ScheduleAuthorizationError(
      'The script task has a later Owner restriction, change or revocation. Bind a new applicable Owner permission before running it.');
  }
}

export function scheduledAuthorizationSnapshot(
  stores: ScheduledAuthorizationStores, conversationId: string,
  context: ScheduledAuthorizationContext,
) {
  const row = stores.schedules.get(context.scheduleId);
  if (!row) throw new ScheduleAuthorizationError('The scheduled task no longer exists.');
  const current = validateScheduledAuthorization(stores, row, conversationId, context.reference);
  return buildScheduledAuthorizationSnapshot(stores, conversationId, current, row);
}

function buildScheduledAuthorizationSnapshot(
  stores: ScheduledAuthorizationStores, conversationId: string,
  current: ScheduledAuthorizationContext, row: ScheduleRow,
) {
  const local = authorizationSnapshot(stores.events, conversationId, stores.ownerAadId);
  const original = authorizationSnapshot(stores.events, current.source.conversationId, stores.ownerAadId);
  const inherited = original.records.filter(record => record.sourceKind !== 'owner-config'
    && (!record.scheduleId || record.scheduleId === row.id)
    && (record.sourceEventId === current.source.id || record.kind !== 'grant'))
    .filter(record => {
      const statement = record.sourceEventId === current.source.id ? current.source : stores.events.get(record.sourceEventId);
      return isOwnerAuthorizationMessage(statement, stores.ownerAadId) && statement.text?.includes(record.quote);
    });
  const records = [...new Map([...inherited, ...local.records].map(record => [record.id, record])).values()]
    .sort((a, b) => Number(a.sourceKind !== 'owner-config') - Number(b.sourceKind !== 'owner-config')
      || a.sourceTs - b.sourceTs || a.recordedAt - b.recordedAt);
  return {
    version: createHash('sha256').update(JSON.stringify([
      local.version, current.reference, current.source.text, row.cron, records,
    ])).digest('hex'),
    records,
  };
}

export function scheduledAuthorizationEvidence(
  stores: ScheduledAuthorizationStores, row: ScheduleRow | null, conversationId: string,
  expected: ScheduleAuthorizationSource,
) {
  if (!row) throw new ScheduleAuthorizationError('The scheduled task no longer exists.');
  const context = validateScheduledAuthorization(stores, row, conversationId, expected);
  const snapshot = buildScheduledAuthorizationSnapshot(stores, conversationId, context, row);
  return {
    scheduleId: row.id, sourceEventId: context.source.id,
    sourceConversationId: context.source.conversationId, sourceTs: context.source.ts,
    ownerAadId: context.reference.ownerAadId,
    originalOwnerMessage: context.source.text,
    records: snapshot.records, version: snapshot.version,
    task: { prompt: row.prompt, displayName: row.displayName, cron: row.cron,
      destination: scheduleFireTarget(row, 'channel') },
  };
}
