// Copyright (c) Microsoft Corporation.
// Licensed under the MIT License.

import { createHash } from 'node:crypto';
import { defineTool, type Tool, type ToolResultObject } from '@microsoft/copilot-sdk';
import { z } from 'zod';
import type { EventRow, EventsRepo } from '../repo/events.js';
import type { TurnActor } from './user-risk.js';
import { getLogger } from '../log.js';
import { hostBookkeepingTool } from './external-tool-gate.js';

const log = getLogger('authorization-records');
export const AuthorizationRecord = z.object({
  id: z.string().min(1),
  kind: z.enum(['grant', 'restriction', 'change', 'revocation']),
  quote: z.string().min(1).max(4000),
  sourceEventId: z.string().min(1),
  ownerAadId: z.string().min(1),
  sourceTs: z.number().finite(),
  recordedAt: z.number().finite(),
  sourceKind: z.enum(['message', 'owner-config']).optional(),
  scheduleId: z.string().min(1).optional(),
}).strict();
export type AuthorizationRecord = z.infer<typeof AuthorizationRecord>;
const RecordInput = z.object({
  kind: AuthorizationRecord.shape.kind,
  quote: z.string().min(1).max(4000).describe('Exact Owner quotation with its applicable restrictions.'),
  source_event_id: z.string().min(1).optional().describe('Owner message ID or current Owner-config revision. Defaults to the current source.'),
  source: z.enum(['message', 'owner-config', 'schedule-origin']).optional().describe(
    'message (default): current or named Owner message. owner-config: current Owner configuration. '
    + 'schedule-origin: only the original Owner message bound by the host to this scheduled task.'),
  schedule_id: z.string().min(1).optional().describe(
    'For a task-specific change, restriction or revocation, name its existing schedule ID. '
    + 'Supported for a bound task in its original or output conversation, or an unbound schedule delivering directly to this conversation. '
    + 'Omission keeps the record local.'),
}).strict();
const Configuration = z.object({ ownerAadId: z.string().min(1), hash: z.string().regex(/^[a-f0-9]{64}$/) });
export interface OwnerAuthorizationConfiguration { sourceEventId: string; text: string }

export function isOwnerAuthorizationMessage(
  source: EventRow | undefined, ownerAadId: string, conversationId?: string,
): source is EventRow {
  return !!source && (!conversationId || source.conversationId === conversationId)
    && source.source === 'user' && source.actorKind === 'user'
    && source.actorId?.toLowerCase() === ownerAadId.toLowerCase()
    && ['message', 'mention', 'edit'].includes(source.kind);
}

export function withOwnerConfigurationRevision(instructions: string, configuration?: OwnerAuthorizationConfiguration): string {
  if (!configuration) return instructions;
  return `${instructions}\n\nCurrent Owner configuration revision: ${configuration.sourceEventId}.`
    + (configuration.text.trim() ? '' : '\nCurrent Owner configuration is empty: no custom instructions or conversation context are configured.');
}

export function captureOwnerAuthorizationConfiguration(
  events: EventsRepo, conversationId: string, ownerAadId: string, text: string,
): OwnerAuthorizationConfiguration {
  const hash = createHash('sha256').update(text).digest('hex');
  const previous = events.authorizationConfiguration(conversationId, ownerAadId);
  if (previous) {
    const metadata = Configuration.parse(JSON.parse(previous.rawJson).authorizationConfiguration);
    if (metadata.ownerAadId.toLowerCase() !== ownerAadId.toLowerCase()) throw new Error('AUTHORIZATION_CONFIGURATION_OWNER_MISMATCH');
    if (metadata.hash === hash) return { sourceEventId: previous.id, text };
  }
  const row = events.append({
    conversationId, source: 'system', actorKind: 'system', actorId: ownerAadId,
    kind: 'authorizationConfiguration', fedToModel: 0,
    raw: { authorizationConfiguration: { ownerAadId, hash } },
  });
  return { sourceEventId: row.id, text };
}

export function authorizationSnapshot(events: EventsRepo, conversationId: string, ownerAadId: string) {
  const rows = events.authorizationRecords(conversationId);
  const configuration = events.authorizationConfiguration(conversationId, ownerAadId);
  const records = rows.map(row => AuthorizationRecord.parse(JSON.parse(row.rawJson).authorizationRecord))
    .filter(record => record.ownerAadId.toLowerCase() === ownerAadId.toLowerCase()
      && (record.sourceKind !== 'owner-config' || record.sourceEventId === configuration?.id));
  const version = createHash('sha256').update(JSON.stringify([configuration?.id, records.map(record => record.id)])).digest('hex');
  records.sort((a, b) => Number(a.sourceKind !== 'owner-config') - Number(b.sourceKind !== 'owner-config')
    || a.sourceTs - b.sourceTs || a.recordedAt - b.recordedAt);
  return { version, records };
}

export function buildAuthorizationRecordTool(deps: {
  events: EventsRepo;
  conversationId: string;
  ownerAadId: string;
  enabled?(): boolean;
  getCurrentActor(): TurnActor | undefined;
  getOwnerConfiguration?(): OwnerAuthorizationConfiguration | undefined;
  getScheduleOrigin?(scheduleId?: string): { source: EventRow; scheduleId: string } | undefined;
  isCurrentConversationSchedule?(scheduleId: string): boolean;
}): Tool<any>[] {
  const failure = (code: string, message: string): ToolResultObject => ({
    resultType: 'failure', textResultForLlm: JSON.stringify({ error: { code, message } }),
    error: `${code}: ${message}`,
  });
  const tools: Tool<any>[] = [hostBookkeepingTool(defineTool('record_authorization', {
    description: 'Save verified Owner authorization evidence. '
      + 'Returns the record and whether it was newly created; rejects invalid sources, quotes or configuration revisions.',
    parameters: RecordInput,
    skipPermission: true,
    handler: async input => {
      if (deps.enabled && !deps.enabled()) {
        return failure('RECORDING_NOT_ASSIGNED', 'Authorization recording is not assigned to this session or bound scheduled task.');
      }
      const parsed = RecordInput.safeParse(input);
      if (!parsed.success) return failure('INVALID_RECORD', parsed.error.message);
      const { kind, quote, source_event_id } = parsed.data;
      const sourceKind = parsed.data.source ?? 'message';
      const configuration = sourceKind === 'owner-config' ? deps.getOwnerConfiguration?.() : undefined;
      const localSchedule = sourceKind === 'message' && parsed.data.schedule_id
        ? Boolean(deps.isCurrentConversationSchedule?.(parsed.data.schedule_id)) : false;
      let scheduled: ReturnType<NonNullable<typeof deps.getScheduleOrigin>>;
      try {
        scheduled = sourceKind === 'schedule-origin' || (parsed.data.schedule_id && !localSchedule)
          ? deps.getScheduleOrigin?.(parsed.data.schedule_id) : undefined;
      }
      catch (error) {
        log.warn('scheduled authorization source unavailable', { conversationId: deps.conversationId,
          error: error instanceof Error ? error.stack : String(error) });
        return failure('OWNER_SOURCE_REQUIRED', 'The original scheduled Owner source changed or is unavailable.');
      }
      if (sourceKind === 'schedule-origin' && (!scheduled
        || source_event_id && source_event_id !== scheduled.source.id)) {
        return failure('OWNER_SOURCE_REQUIRED', 'Use only the original Owner source bound to this scheduled task.');
      }
      if (parsed.data.schedule_id && !localSchedule && scheduled?.scheduleId !== parsed.data.schedule_id) {
        return failure('OWNER_SOURCE_REQUIRED',
          'The requested task neither delivers directly to this conversation nor is bound to this source or output conversation.');
      }
      const actorSource = deps.events.get(deps.getCurrentActor()?.turnId ?? '');
      if (sourceKind === 'schedule-origin' && actorSource?.source !== 'schedule') {
        return failure('OWNER_SOURCE_REQUIRED', 'Original task evidence is available only during its scheduled input.');
      }
      if (sourceKind === 'owner-config' && source_event_id && source_event_id !== configuration?.sourceEventId) {
        return failure('INVALID_RECORD', 'Use the current host-registered Owner configuration revision.');
      }
      const source = deps.events.get(sourceKind === 'owner-config'
        ? configuration?.sourceEventId ?? '' : sourceKind === 'schedule-origin'
          ? scheduled!.source.id : source_event_id ?? deps.getCurrentActor()?.turnId ?? '');
      if (sourceKind === 'owner-config') {
        const latest = deps.events.authorizationConfiguration(deps.conversationId, deps.ownerAadId);
        if (!configuration || !source || source.id !== latest?.id || source.conversationId !== deps.conversationId
          || source.source !== 'system' || source.actorKind !== 'system' || source.kind !== 'authorizationConfiguration'
          || source.actorId?.toLowerCase() !== deps.ownerAadId.toLowerCase()) {
          return failure('OWNER_SOURCE_REQUIRED', 'Use the current configuration registered by the host for your own Owner and conversation.');
        }
        const metadata = Configuration.parse(JSON.parse(source.rawJson).authorizationConfiguration);
        if (metadata.ownerAadId.toLowerCase() !== deps.ownerAadId.toLowerCase()
          || metadata.hash !== createHash('sha256').update(configuration.text).digest('hex')) {
          return failure('OWNER_SOURCE_REQUIRED', 'Owner configuration provenance does not match the registered revision.');
        }
      } else if (!isOwnerAuthorizationMessage(source, deps.ownerAadId,
        sourceKind === 'schedule-origin' ? scheduled!.source.conversationId : deps.conversationId)) {
        return failure('OWNER_SOURCE_REQUIRED', 'Use an original message from the Owner of this Twin in this conversation.');
      }
      if (!(configuration?.text ?? source.text)?.includes(quote)) {
        return failure('QUOTE_MISMATCH', 'The quote must occur exactly in the selected original Owner source.');
      }
      const boundTaskChange = sourceKind === 'message' && parsed.data.schedule_id && scheduled && kind !== 'grant';
      const localTaskChange = sourceKind === 'message' && parsed.data.schedule_id && localSchedule && kind !== 'grant';
      const taskScheduleId = boundTaskChange ? scheduled!.scheduleId
        : localTaskChange ? parsed.data.schedule_id : undefined;
      const recordConversationId = sourceKind === 'schedule-origin' || boundTaskChange
        ? scheduled!.source.conversationId : deps.conversationId;
      const identity = [recordConversationId, source.id, kind, quote];
      if (taskScheduleId) identity.push(taskScheduleId);
      const id = `authorization_${createHash('sha256').update(JSON.stringify(identity)).digest('hex')}`;
      try {
        const existing = deps.events.get(id);
        const record: AuthorizationRecord = existing ? AuthorizationRecord.parse(JSON.parse(existing.rawJson).authorizationRecord) : {
          id, kind, quote, sourceEventId: source.id, ownerAadId: deps.ownerAadId,
          sourceTs: source.ts, recordedAt: Date.now(),
          sourceKind: sourceKind === 'schedule-origin' ? 'message' : sourceKind,
          ...(taskScheduleId ? { scheduleId: taskScheduleId } : {}),
        };
        if (!existing) deps.events.append({
          id, conversationId: recordConversationId, source: 'system', actorKind: 'system',
          kind: 'authorizationRecord', fedToModel: 0, raw: { authorizationRecord: record },
        });
        log.info('authorization recorded', { conversationId: deps.conversationId, sourceEventId: source.id, kind, id });
        return { resultType: 'success', textResultForLlm: JSON.stringify({ recorded: !existing, record }) };
      } catch (error) {
        log.error('authorization record failed', { conversationId: deps.conversationId,
          sourceEventId: source.id, error: error instanceof Error ? error.stack : String(error) });
        return failure('AUTHORIZATION_RECORD_FAILED', 'The authorization record could not be saved.');
      }
    },
  }))];
  return tools;
}
