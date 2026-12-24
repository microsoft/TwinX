// Copyright (c) Microsoft Corporation.
// Licensed under the MIT License.

import { createHash } from 'node:crypto';
import type {
  CopilotSession,
  ElicitationContext,
  ElicitationFieldValue,
  ElicitationHandlerResult,
  ElicitationRequestedData,
  ElicitationCompletedData,
  ElicitationSchema,
} from '@microsoft/copilot-sdk';
import { z } from 'zod';
import { redactDiagnosticText } from '../diagnostic-redaction.js';
import { getLogger } from '../log.js';
import type { TeamsCardDeliveryRef } from './native-permissions.js';

type ElicitationDecisionRequest = Parameters<CopilotSession['rpc']['ui']['handlePendingElicitation']>[0];

const log = getLogger('native-elicitations');

export const NATIVE_ELICITATION_ACTION = 'nativeElicitationDecision';
export const NATIVE_ELICITATION_RELAY_CAP = 'native-elicitation-cards-v1';
const CARD_BYTE_LIMIT = 24_000;
const MAX_TEAMS_CARD_FIELDS = 6;
const MAX_TEAMS_CARD_CHOICES = 20;
const MAX_QUICK_BUTTON_CHOICES = 4;
const RECENT_RESOLVED_TTL_MS = 5 * 60_000;

export type NativeElicitationAction = 'accept' | 'decline' | 'cancel';
export type NativeElicitationState = 'pending' | 'deciding' | 'accepted' | 'declined' | 'cancelled' | 'expired';
export type NativeElicitationSurface = 'console' | 'teams';
export type NativeElicitationTeamsFormMode = 'quick-buttons' | 'form' | 'console-only';

export interface ElicitationChoiceOption {
  value: string;
  label: string;
}

export type NormalizedElicitationField =
  | {
    kind: 'enum';
    name: string;
    title: string;
    description?: string;
    required: boolean;
    options: ElicitationChoiceOption[];
    defaultValue?: string;
  }
  | {
    kind: 'multi-select';
    name: string;
    title: string;
    description?: string;
    required: boolean;
    options: ElicitationChoiceOption[];
    minItems?: number;
    maxItems?: number;
    defaultValue?: string[];
  }
  | {
    kind: 'boolean';
    name: string;
    title: string;
    description?: string;
    required: boolean;
    defaultValue?: boolean;
  }
  | {
    kind: 'number';
    name: string;
    title: string;
    description?: string;
    required: boolean;
    minimum?: number;
    maximum?: number;
    defaultValue?: number;
  }
  | {
    kind: 'integer';
    name: string;
    title: string;
    description?: string;
    required: boolean;
    minimum?: number;
    maximum?: number;
    defaultValue?: number;
  }
  | {
    kind: 'string';
    name: string;
    title: string;
    description?: string;
    required: boolean;
    minLength?: number;
    maxLength?: number;
    format?: 'email' | 'uri' | 'date' | 'date-time';
    defaultValue?: string;
  };

export interface NativeElicitationSummary {
  source: string;
  sourceDisplayName: string;
  message: string;
  executionIdentity: string;
  persistenceWarning?: string;
}

export interface NativeElicitationView {
  botAppId: string;
  conversationId: string;
  isTestChat: boolean;
  sessionId: string;
  requestId: string;
  promptDigest: string;
  createdAt: string;
  state: NativeElicitationState;
  summary: NativeElicitationSummary;
  fields: NormalizedElicitationField[];
  unsupportedFields: string[];
  teamsFormMode: NativeElicitationTeamsFormMode;
  decidedBy?: {
    surface: NativeElicitationSurface;
    principal: string;
    decidedAt: string;
  };
  teamsCardStatus?: 'not-applicable' | 'sent' | 'unavailable';
  outcomeMessage?: string;
}

export interface NativeElicitationTeamsTransport {
  sendCard: (input: {
    conversationId: string;
    card: Record<string, unknown>;
  }) => Promise<{ delivery?: TeamsCardDeliveryRef; unavailableReason?: string }>;
  updateCard: (input: {
    delivery: TeamsCardDeliveryRef;
    card: Record<string, unknown>;
  }) => Promise<void>;
}

export type NativeElicitationRpcSubmit = (
  params: ElicitationDecisionRequest,
) => Promise<{ success: boolean }>;

interface PendingNativeElicitationRecord {
  botAppId: string;
  conversationId: string;
  isTestChat: boolean;
  sessionId: string;
  sessionEpoch: number;
  requestId: string;
  promptDigest: string;
  createdAt: string;
  state: NativeElicitationState;
  summary: NativeElicitationSummary;
  fields: NormalizedElicitationField[];
  unsupportedFields: string[];
  teamsFormMode: NativeElicitationTeamsFormMode;
  decidedBy?: {
    surface: NativeElicitationSurface;
    principal: string;
    decidedAt: string;
  };
  teamsCard?: TeamsCardDeliveryRef;
  teamsCardStatus: 'not-applicable' | 'sent' | 'unavailable';
  outcomeMessage?: string;
  resolvedAtMs?: number;
  submitDecision: NativeElicitationRpcSubmit;
  isSessionActive: () => boolean;
  waiters: Array<(result: ElicitationHandlerResult) => void>;
}

export interface RegisterPendingElicitationInput {
  conversationId: string;
  isTestChat: boolean;
  sessionId: string;
  sessionEpoch: number;
  event: Pick<
    ElicitationRequestedData,
    'requestId' | 'message' | 'mode' | 'elicitationSource' | 'elicitationSourceDisplayName' | 'url'
  > & {
    requestedSchema?: ElicitationSchema | ElicitationRequestedData['requestedSchema'];
  };
  executionIdentity: string;
  submitDecision: NativeElicitationRpcSubmit;
  isSessionActive: () => boolean;
}

export interface SubmitNativeElicitationDecisionInput {
  botAppId: string;
  conversationId: string;
  sessionId: string;
  requestId: string;
  promptDigest: string;
  action: string;
  content?: Record<string, unknown>;
  /** Teams card indexed form fields (`f_0`, `f_1`, ...) mapped to schema fields by index. */
  teamsIndexedInputs?: Record<string, unknown>;
  /** Teams 1-click quick-button preset field/value pair. */
  teamsPreset?: { field: string; value: string };
  surface: NativeElicitationSurface;
  principal: string;
  /** Required when surface === 'teams' to bind the click to the exact owner-private card message. */
  replyToId?: string;
  /** Optional conversation matcher (e.g. Teams personal-chat alias or thread parent). */
  matchesConversation?: (recordConversationId: string) => boolean;
}

export type NativeElicitationDecisionOutcome =
  | { ok: true; state: 'accepted' | 'declined' | 'cancelled'; view: NativeElicitationView }
  | { ok: false; code: string; message: string; view?: NativeElicitationView };

function cleanText(raw: unknown, maxLen: number): string {
  if (typeof raw !== 'string') return '';
  const stripped = redactDiagnosticText(raw)
    .replace(/[\x00-\x08\x0b\x0c\x0e-\x1f\x7f]/g, ' ')
    .replace(/\s+/g, ' ')
    .trim();
  if (stripped.length <= maxLen) return stripped;
  return `${stripped.slice(0, Math.max(1, maxLen - 1))}…`;
}

export function isUrlModeElicitation(mode: unknown): boolean {
  return mode === 'url';
}

export function normalizeElicitationSchema(
  schema: unknown,
): { fields: NormalizedElicitationField[]; unsupportedFields: string[] } {
  if (!schema || typeof schema !== 'object' || Array.isArray(schema)) {
    return { fields: [], unsupportedFields: [] };
  }
  const obj = schema as { type?: unknown; properties?: unknown; required?: unknown };
  if (obj.type !== 'object' || !obj.properties || typeof obj.properties !== 'object' || Array.isArray(obj.properties)) {
    return { fields: [], unsupportedFields: [] };
  }
  const requiredSet = new Set<string>(
    Array.isArray(obj.required) ? obj.required.filter((r): r is string => typeof r === 'string') : [],
  );
  const fields: NormalizedElicitationField[] = [];
  const unsupportedFields: string[] = [];

  for (const [name, rawDef] of Object.entries(obj.properties as Record<string, unknown>)) {
    if (!rawDef || typeof rawDef !== 'object' || Array.isArray(rawDef)) {
      unsupportedFields.push(name);
      continue;
    }
    const def = rawDef as Record<string, unknown>;
    const title = cleanText(def.title, 120) || cleanText(name, 120) || name;
    const description = cleanText(def.description, 320) || undefined;
    const required = requiredSet.has(name);

    if (def.type === 'string') {
      if (Array.isArray(def.enum) && def.enum.length > 0 && def.enum.every(v => typeof v === 'string')) {
        const enumVals = def.enum as string[];
        const enumNames = Array.isArray(def.enumNames) ? def.enumNames : [];
        const options: ElicitationChoiceOption[] = enumVals.map((val, idx) => ({
          value: val,
          label: cleanText(enumNames[idx], 120) || cleanText(val, 120) || val,
        }));
        fields.push({
          kind: 'enum',
          name,
          title,
          ...(description ? { description } : {}),
          required,
          options,
          ...(typeof def.default === 'string' && enumVals.includes(def.default) ? { defaultValue: def.default } : {}),
        });
        continue;
      }
      if (Array.isArray(def.oneOf) && def.oneOf.length > 0) {
        const options: ElicitationChoiceOption[] = [];
        let valid = true;
        for (const item of def.oneOf) {
          if (!item || typeof item !== 'object' || typeof (item as { const?: unknown }).const !== 'string') {
            valid = false;
            break;
          }
          const constVal = (item as { const: string; title?: unknown }).const;
          const label = cleanText((item as { title?: unknown }).title, 120) || cleanText(constVal, 120) || constVal;
          options.push({ value: constVal, label });
        }
        if (valid && options.length > 0) {
          fields.push({
            kind: 'enum',
            name,
            title,
            ...(description ? { description } : {}),
            required,
            options,
            ...(typeof def.default === 'string' && options.some(o => o.value === def.default) ? { defaultValue: def.default } : {}),
          });
          continue;
        }
        unsupportedFields.push(name);
        continue;
      }
      const fmt = def.format;
      const format = fmt === 'email' || fmt === 'uri' || fmt === 'date' || fmt === 'date-time' ? fmt : undefined;
      fields.push({
        kind: 'string',
        name,
        title,
        ...(description ? { description } : {}),
        required,
        ...(typeof def.minLength === 'number' && Number.isFinite(def.minLength) ? { minLength: def.minLength } : {}),
        ...(typeof def.maxLength === 'number' && Number.isFinite(def.maxLength) ? { maxLength: def.maxLength } : {}),
        ...(format ? { format } : {}),
        ...(typeof def.default === 'string' ? { defaultValue: def.default } : {}),
      });
      continue;
    }

    if (def.type === 'boolean') {
      fields.push({
        kind: 'boolean',
        name,
        title,
        ...(description ? { description } : {}),
        required,
        ...(typeof def.default === 'boolean' ? { defaultValue: def.default } : {}),
      });
      continue;
    }

    if (def.type === 'number' || def.type === 'integer') {
      fields.push({
        kind: def.type,
        name,
        title,
        ...(description ? { description } : {}),
        required,
        ...(typeof def.minimum === 'number' && Number.isFinite(def.minimum) ? { minimum: def.minimum } : {}),
        ...(typeof def.maximum === 'number' && Number.isFinite(def.maximum) ? { maximum: def.maximum } : {}),
        ...(typeof def.default === 'number' && Number.isFinite(def.default) ? { defaultValue: def.default } : {}),
      });
      continue;
    }

    if (def.type === 'array' && def.items && typeof def.items === 'object' && !Array.isArray(def.items)) {
      const items = def.items as Record<string, unknown>;
      let options: ElicitationChoiceOption[] | null = null;
      if (items.type === 'string' && Array.isArray(items.enum) && items.enum.length > 0 && items.enum.every(v => typeof v === 'string')) {
        options = (items.enum as string[]).map(val => ({ value: val, label: cleanText(val, 120) || val }));
      } else if (Array.isArray(items.anyOf) && items.anyOf.length > 0) {
        const parsedOpts: ElicitationChoiceOption[] = [];
        let valid = true;
        for (const item of items.anyOf) {
          if (!item || typeof item !== 'object' || typeof (item as { const?: unknown }).const !== 'string') {
            valid = false;
            break;
          }
          const constVal = (item as { const: string; title?: unknown }).const;
          parsedOpts.push({ value: constVal, label: cleanText((item as { title?: unknown }).title, 120) || cleanText(constVal, 120) || constVal });
        }
        if (valid && parsedOpts.length > 0) options = parsedOpts;
      }
      if (options) {
        const allowed = new Set(options.map(o => o.value));
        const defaultValue = Array.isArray(def.default)
          ? def.default.filter((v): v is string => typeof v === 'string' && allowed.has(v))
          : undefined;
        fields.push({
          kind: 'multi-select',
          name,
          title,
          ...(description ? { description } : {}),
          required,
          options,
          ...(typeof def.minItems === 'number' && Number.isFinite(def.minItems) ? { minItems: def.minItems } : {}),
          ...(typeof def.maxItems === 'number' && Number.isFinite(def.maxItems) ? { maxItems: def.maxItems } : {}),
          ...(defaultValue && defaultValue.length > 0 ? { defaultValue } : {}),
        });
        continue;
      }
    }

    unsupportedFields.push(name);
  }

  return { fields, unsupportedFields };
}

function isPersistentAlwaysOption(opt: ElicitationChoiceOption): boolean {
  const val = opt.value.trim().toLowerCase();
  return val === 'always' || val === 'allow_always' || val === 'always_allow'
    || /\balways\s+allow\b/i.test(opt.label);
}

export function detectPersistenceWarning(
  source: string,
  fields: readonly NormalizedElicitationField[],
): string | undefined {
  const hasAlwaysChoice = fields.some(f =>
    (f.kind === 'enum' || f.kind === 'multi-select') && f.options.some(isPersistentAlwaysOption),
  );
  if (!hasAlwaysChoice) return undefined;
  const label = source === 'computer-use' ? 'Computer Use' : (source || 'This MCP server');
  return `Choosing "Always allow" persists approval inside ${label} beyond this turn. Prefer a one-time option if unsure, especially in shared chats.`;
}

export function determineTeamsFormMode(
  fields: readonly NormalizedElicitationField[],
  unsupportedFields: readonly string[],
): NativeElicitationTeamsFormMode {
  if (unsupportedFields.length > 0 || fields.length > MAX_TEAMS_CARD_FIELDS) {
    return 'console-only';
  }
  for (const field of fields) {
    if ((field.kind === 'enum' || field.kind === 'multi-select') && field.options.length > MAX_TEAMS_CARD_CHOICES) {
      return 'console-only';
    }
  }
  if (
    fields.length === 1
    && fields[0].kind === 'enum'
    && fields[0].required
    && fields[0].options.length >= 1
    && fields[0].options.length <= MAX_QUICK_BUTTON_CHOICES
  ) {
    return 'quick-buttons';
  }
  return 'form';
}

export function summarizeElicitationRequest(
  event: RegisterPendingElicitationInput['event'],
  executionIdentity: string,
  fields: readonly NormalizedElicitationField[],
): NativeElicitationSummary {
  const source = cleanText(event.elicitationSource, 120) || 'agent';
  const sourceDisplayName = cleanText(event.elicitationSourceDisplayName, 160)
    || (source === 'computer-use' ? 'Computer Use' : source === 'browser-use' ? 'Browser Use' : source);
  const message = cleanText(event.message, 1000) || 'Input requested by tool.';
  const identity = cleanText(executionIdentity || 'Owner session', 120) || 'Owner session';
  const persistenceWarning = detectPersistenceWarning(source, fields);
  return {
    source,
    sourceDisplayName,
    message,
    executionIdentity: identity,
    ...(persistenceWarning ? { persistenceWarning } : {}),
  };
}

/**
 * Digest binds every submission to the exact bot, conversation, session,
 * requestId, source, message, executionIdentity, and normalized field schema.
 * Intentionally excludes late-arriving `sourceDisplayName` so `onElicitationRequest`
 * and `elicitation.requested` always produce the identical digest.
 */
export function computePromptDigest(input: {
  botAppId: string;
  conversationId: string;
  sessionId: string;
  requestId: string;
  source: string;
  message: string;
  executionIdentity: string;
  fields: readonly NormalizedElicitationField[];
  unsupportedFields: readonly string[];
}): string {
  const canonical = JSON.stringify({
    botAppId: input.botAppId.toLowerCase(),
    conversationId: input.conversationId,
    sessionId: input.sessionId,
    requestId: input.requestId,
    source: input.source,
    message: input.message,
    executionIdentity: input.executionIdentity,
    fields: input.fields,
    unsupportedFields: input.unsupportedFields,
  });
  return createHash('sha256').update(canonical).digest('hex').slice(0, 32);
}

export function validateElicitationContent(
  fields: readonly NormalizedElicitationField[],
  unsupportedFields: readonly string[],
  rawContent: Record<string, unknown> | undefined,
  surface: NativeElicitationSurface,
): { ok: true; content: Record<string, ElicitationFieldValue> } | { ok: false; message: string } {
  if (unsupportedFields.length > 0) {
    return {
      ok: false,
      message: `Cannot submit unsupported schema field(s): ${unsupportedFields.join(', ')}. Decline or cancel instead.`,
    };
  }
  const input = rawContent ?? {};
  const fieldByName = new Map(fields.map(f => [f.name, f]));
  for (const key of Object.keys(input)) {
    if (!fieldByName.has(key)) {
      return { ok: false, message: `Unknown form field "${key}".` };
    }
  }

  const out: Record<string, ElicitationFieldValue> = {};
  for (const field of fields) {
    const raw = input[field.name];
    const missing = raw === undefined || raw === null || (typeof raw === 'string' && raw.length === 0 && field.kind !== 'string');
    if (missing) {
      if (field.required) {
        return { ok: false, message: `Field "${field.title}" is required.` };
      }
      continue;
    }

    if (field.kind === 'enum') {
      if (typeof raw !== 'string') {
        return { ok: false, message: `Field "${field.title}" must be a string choice.` };
      }
      if (!field.options.some(o => o.value === raw)) {
        return { ok: false, message: `Field "${field.title}" has an invalid choice.` };
      }
      out[field.name] = raw;
      continue;
    }

    if (field.kind === 'multi-select') {
      if (!Array.isArray(raw) || !raw.every((v): v is string => typeof v === 'string')) {
        return { ok: false, message: `Field "${field.title}" must be a list of string selections.` };
      }
      const allowed = new Set(field.options.map(o => o.value));
      for (const v of raw) {
        if (!allowed.has(v)) {
          return { ok: false, message: `Field "${field.title}" contains an invalid selection.` };
        }
      }
      const deduped = [...new Set(raw)];
      if (field.required && deduped.length === 0) {
        return { ok: false, message: `Field "${field.title}" requires at least one selection.` };
      }
      if (field.minItems !== undefined && deduped.length < field.minItems) {
        return { ok: false, message: `Field "${field.title}" requires at least ${field.minItems} item(s).` };
      }
      if (field.maxItems !== undefined && deduped.length > field.maxItems) {
        return { ok: false, message: `Field "${field.title}" allows at most ${field.maxItems} item(s).` };
      }
      out[field.name] = deduped;
      continue;
    }

    if (field.kind === 'boolean') {
      if (typeof raw === 'boolean') {
        out[field.name] = raw;
      } else if (surface === 'teams' && (raw === 'true' || raw === 'false')) {
        out[field.name] = raw === 'true';
      } else {
        return { ok: false, message: `Field "${field.title}" must be a boolean.` };
      }
      continue;
    }

    if (field.kind === 'number' || field.kind === 'integer') {
      let num: number;
      if (typeof raw === 'number') {
        num = raw;
      } else if (surface === 'teams' && typeof raw === 'string' && raw.trim() !== '') {
        num = Number(raw.trim());
      } else {
        return { ok: false, message: `Field "${field.title}" must be a number.` };
      }
      if (!Number.isFinite(num)) {
        return { ok: false, message: `Field "${field.title}" must be a finite number.` };
      }
      if (field.kind === 'integer' && !Number.isInteger(num)) {
        return { ok: false, message: `Field "${field.title}" must be an integer.` };
      }
      if (field.minimum !== undefined && num < field.minimum) {
        return { ok: false, message: `Field "${field.title}" must be at least ${field.minimum}.` };
      }
      if (field.maximum !== undefined && num > field.maximum) {
        return { ok: false, message: `Field "${field.title}" must be at most ${field.maximum}.` };
      }
      out[field.name] = num;
      continue;
    }

    // kind === 'string'
    if (typeof raw !== 'string') {
      return { ok: false, message: `Field "${field.title}" must be a string.` };
    }
    if (field.required && raw.trim().length === 0) {
      return { ok: false, message: `Field "${field.title}" is required.` };
    }
    if (!field.required && raw.length === 0) {
      continue;
    }
    if (field.minLength !== undefined && raw.length < field.minLength) {
      return { ok: false, message: `Field "${field.title}" must be at least ${field.minLength} character(s).` };
    }
    if (field.maxLength !== undefined && raw.length > field.maxLength) {
      return { ok: false, message: `Field "${field.title}" must be at most ${field.maxLength} character(s).` };
    }
    if (field.format === 'email' && !z.string().email().safeParse(raw).success) {
      return { ok: false, message: `Field "${field.title}" must be a valid email address.` };
    }
    if (field.format === 'uri') {
      try {
        new URL(raw);
      } catch {
        return { ok: false, message: `Field "${field.title}" must be a valid URL.` };
      }
    }
    if (field.format === 'date' && !/^\d{4}-\d{2}-\d{2}$/.test(raw)) {
      return { ok: false, message: `Field "${field.title}" must be a date (YYYY-MM-DD).` };
    }
    if (field.format === 'date-time' && Number.isNaN(Date.parse(raw))) {
      return { ok: false, message: `Field "${field.title}" must be a valid date-time.` };
    }
    out[field.name] = raw;
  }

  return { ok: true, content: out };
}

const cardActionEnvelopeSchema = z.object({
  action: z.literal(NATIVE_ELICITATION_ACTION),
  botAppId: z.string().trim().min(1).max(128),
  conversationId: z.string().trim().min(1).max(2048),
  sessionId: z.string().trim().min(1).max(256),
  requestId: z.string().trim().min(1).max(256),
  digest: z.string().regex(/^[0-9a-f]{32}$/),
  elicitationAction: z.enum(['accept', 'decline', 'cancel']),
  presetField: z.string().min(1).max(128).optional(),
  presetValue: z.string().max(512).optional(),
}).strict();

export interface ParsedNativeElicitationCardAction {
  action: typeof NATIVE_ELICITATION_ACTION;
  botAppId: string;
  conversationId: string;
  sessionId: string;
  requestId: string;
  digest: string;
  elicitationAction: NativeElicitationAction;
  presetField?: string;
  presetValue?: string;
  indexedInputs: Record<string, string | number | boolean>;
}

const ENVELOPE_KEYS = new Set([
  'action', 'botAppId', 'conversationId', 'sessionId', 'requestId', 'digest',
  'elicitationAction', 'presetField', 'presetValue',
]);

export function isNativeElicitationCardAction(value: unknown): boolean {
  return !!value && typeof value === 'object' && !Array.isArray(value)
    && 'action' in value && (value as { action?: unknown }).action === NATIVE_ELICITATION_ACTION;
}

export function parseNativeElicitationCardAction(value: unknown): ParsedNativeElicitationCardAction | null {
  if (!isNativeElicitationCardAction(value)) return null;
  const obj = value as Record<string, unknown>;
  const envelope: Record<string, unknown> = {};
  const indexedInputs: Record<string, string | number | boolean> = {};
  let fieldCount = 0;

  for (const [k, v] of Object.entries(obj)) {
    if (ENVELOPE_KEYS.has(k)) {
      envelope[k] = v;
    } else if (/^f_\d+$/.test(k)) {
      fieldCount++;
      if (fieldCount > 32) return null;
      if (typeof v === 'string' || typeof v === 'number' || typeof v === 'boolean') {
        indexedInputs[k] = v;
      } else if (v !== undefined && v !== null) {
        return null;
      }
    } else {
      return null;
    }
  }

  const parsed = cardActionEnvelopeSchema.safeParse(envelope);
  if (!parsed.success) return null;
  if ((parsed.data.presetField !== undefined) !== (parsed.data.presetValue !== undefined)) {
    return null;
  }
  return { ...parsed.data, indexedInputs };
}

const plain = (value: string) => value.replace(/([\\`*_[\]<>#|~-])/g, '\\$1');

export function nativeElicitationCard(view: NativeElicitationView): Record<string, unknown> {
  const statusHeading: Record<NativeElicitationState, string> = {
    pending: 'Input / approval required (Owner only)',
    deciding: 'Submitting response…',
    accepted: 'Response submitted',
    declined: 'Request declined',
    cancelled: 'Request cancelled',
    expired: 'Request expired',
  };

  const buildCard = (msgMax: number, forceConsoleOnly: boolean): Record<string, unknown> => {
    const messageText = view.summary.message.length <= msgMax
      ? view.summary.message
      : `${view.summary.message.slice(0, Math.max(1, msgMax - 1))}…`;
    const facts = [
      { title: 'Source', value: plain(view.summary.sourceDisplayName) },
      { title: 'Identity', value: plain(view.summary.executionIdentity) },
      { title: 'Request', value: plain(view.requestId.slice(0, 36)) },
    ];
    if (view.decidedBy) {
      facts.push({
        title: 'Decided',
        value: plain(`${view.state} via ${view.decidedBy.surface} (${view.decidedBy.principal})`),
      });
    }

    const body: Record<string, unknown>[] = [
      {
        type: 'TextBlock',
        text: plain(statusHeading[view.state]),
        weight: 'Bolder',
        size: 'Medium',
        wrap: true,
      },
      {
        type: 'TextBlock',
        text: plain(messageText),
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
    ];

    if (view.state === 'pending' && view.summary.persistenceWarning) {
      body.push({
        type: 'TextBlock',
        text: plain(`⚠️ ${view.summary.persistenceWarning}`),
        color: 'Warning',
        size: 'Small',
        wrap: true,
      });
    }

    const effectiveMode: NativeElicitationTeamsFormMode = forceConsoleOnly ? 'console-only' : view.teamsFormMode;
    const actions: Record<string, unknown>[] = [];

    if (view.state === 'pending') {
      const payloadBase = {
        action: NATIVE_ELICITATION_ACTION,
        botAppId: view.botAppId,
        conversationId: view.conversationId,
        sessionId: view.sessionId,
        requestId: view.requestId,
        digest: view.promptDigest,
      };

      if (effectiveMode === 'quick-buttons' && view.fields.length === 1 && view.fields[0].kind === 'enum') {
        const field = view.fields[0];
        for (const opt of field.options) {
          actions.push({
            type: 'Action.Submit',
            title: opt.label.slice(0, 60),
            ...(isPersistentAlwaysOption(opt) ? {} : { style: 'positive' }),
            associatedInputs: 'none',
            data: {
              ...payloadBase,
              elicitationAction: 'accept',
              presetField: field.name,
              presetValue: opt.value,
            },
          });
        }
        actions.push({
          type: 'Action.Submit',
          title: 'Decline',
          style: 'destructive',
          associatedInputs: 'none',
          data: { ...payloadBase, elicitationAction: 'decline' },
        });
      } else if (effectiveMode === 'form') {
        view.fields.forEach((field, idx) => {
          const id = `f_${idx}`;
          const label = field.required ? `${field.title} *` : field.title;
          if (field.kind === 'enum') {
            // Use opaque choice indices (`c_<optIdx>`) so option values containing commas,
            // whitespace, or special characters always round-trip losslessly.
            const defaultIdx = field.defaultValue !== undefined
              ? field.options.findIndex(o => o.value === field.defaultValue)
              : -1;
            body.push({
              type: 'Input.ChoiceSet',
              id,
              label,
              isRequired: field.required,
              isMultiSelect: false,
              style: field.options.length <= 4 ? 'expanded' : 'compact',
              ...(defaultIdx >= 0 ? { value: `c_${defaultIdx}` } : {}),
              choices: field.options.map((o, optIdx) => ({ title: o.label, value: `c_${optIdx}` })),
            });
          } else if (field.kind === 'multi-select') {
            // Opaque choice indices prevent Adaptive Card CSV joining from splitting
            // raw option values that contain commas (e.g. "A,B" vs ["A", "B"]).
            const defaultTokens = (field.defaultValue ?? [])
              .map(v => field.options.findIndex(o => o.value === v))
              .filter(optIdx => optIdx >= 0)
              .map(optIdx => `c_${optIdx}`);
            body.push({
              type: 'Input.ChoiceSet',
              id,
              label,
              isRequired: field.required,
              isMultiSelect: true,
              ...(defaultTokens.length > 0 ? { value: defaultTokens.join(',') } : {}),
              choices: field.options.map((o, optIdx) => ({ title: o.label, value: `c_${optIdx}` })),
            });
          } else if (field.kind === 'boolean') {
            body.push({
              type: 'Input.Toggle',
              id,
              title: label,
              valueOn: 'true',
              valueOff: 'false',
              value: field.defaultValue ? 'true' : 'false',
            });
          } else if (field.kind === 'number' || field.kind === 'integer') {
            body.push({
              type: 'Input.Number',
              id,
              label,
              isRequired: field.required,
              ...(field.minimum !== undefined ? { min: field.minimum } : {}),
              ...(field.maximum !== undefined ? { max: field.maximum } : {}),
              ...(field.defaultValue !== undefined ? { value: field.defaultValue } : {}),
            });
          } else {
            body.push({
              type: 'Input.Text',
              id,
              label,
              isRequired: field.required,
              ...(field.maxLength !== undefined ? { maxLength: field.maxLength } : {}),
              ...(field.format === 'email' ? { style: 'email' } : field.format === 'uri' ? { style: 'url' } : {}),
              ...(field.defaultValue !== undefined ? { value: field.defaultValue } : {}),
            });
          }
        });
        actions.push({
          type: 'Action.Submit',
          title: view.fields.length === 0 ? 'Accept' : 'Submit',
          style: 'positive',
          associatedInputs: view.fields.length === 0 ? 'none' : 'auto',
          data: { ...payloadBase, elicitationAction: 'accept' },
        });
        actions.push({
          type: 'Action.Submit',
          title: 'Decline',
          style: 'destructive',
          associatedInputs: 'none',
          data: { ...payloadBase, elicitationAction: 'decline' },
        });
      } else {
        body.push({
          type: 'TextBlock',
          text: 'This form has complex or oversized fields — open your local Twin Console to submit, or click Decline below.',
          isSubtle: true,
          size: 'Small',
          wrap: true,
        });
        actions.push({
          type: 'Action.Submit',
          title: 'Decline',
          style: 'destructive',
          associatedInputs: 'none',
          data: { ...payloadBase, elicitationAction: 'decline' },
        });
      }

      body.push({
        type: 'TextBlock',
        text: 'Only you can see this card. You can also respond in the local Twin Console.',
        isSubtle: true,
        size: 'Small',
        wrap: true,
      });
    }

    const card: Record<string, unknown> = {
      type: 'AdaptiveCard',
      $schema: 'http://adaptivecards.io/schemas/adaptive-card.json',
      version: '1.4',
      body,
    };
    if (actions.length > 0) card.actions = actions;
    return card;
  };

  let card = buildCard(600, false);
  if (Buffer.byteLength(JSON.stringify(card), 'utf8') > CARD_BYTE_LIMIT) {
    card = buildCard(240, true);
  }
  return card;
}

function recordKey(conversationId: string, sessionId: string, requestId: string): string {
  return `${conversationId}\u0000${sessionId}\u0000${requestId}`;
}

function completedEpochKey(conversationId: string, sessionId: string, sessionEpoch: number, requestId: string): string {
  return `${conversationId}\u0000${sessionId}\u0000${sessionEpoch}\u0000${requestId}`;
}

function decodeTeamsChoiceIndex(token: string, optionCount: number): number | null {
  const m = /^c_(\d+)$/.exec(token.trim());
  if (!m) return null;
  const idx = Number.parseInt(m[1], 10);
  return Number.isInteger(idx) && idx >= 0 && idx < optionCount ? idx : null;
}

export class NativeElicitationManager {
  private readonly records = new Map<string, PendingNativeElicitationRecord>();
  /** Tracks SDK completions per (conversation, session, epoch, requestId) so late
   *  `ui.snapshot()` hydration cannot resurrect an already-completed request. */
  private readonly completedByEpoch = new Map<string, { action?: ElicitationCompletedData['action']; atMs: number }>();
  /** Manager-scoped monotonic generation counter shared across workers so a
   *  replacement worker never reuses an earlier worker's sessionEpoch. */
  private nextEpochCounter = 0;

  constructor(private readonly opts: {
    botAppId: string;
    ownerAadId: string;
    teams?: NativeElicitationTeamsTransport;
    onChanged?: (conversationId: string, views: NativeElicitationView[]) => void;
    resolveConversationId?: (conversationId: string) => string;
    now?: () => number;
  }) {}

  allocateEpoch(): number {
    return ++this.nextEpochCounter;
  }

  private now(): number {
    return this.opts.now ? this.opts.now() : Date.now();
  }

  private toView(rec: PendingNativeElicitationRecord): NativeElicitationView {
    return {
      botAppId: rec.botAppId,
      conversationId: rec.conversationId,
      isTestChat: rec.isTestChat,
      sessionId: rec.sessionId,
      requestId: rec.requestId,
      promptDigest: rec.promptDigest,
      createdAt: rec.createdAt,
      state: rec.state,
      summary: { ...rec.summary },
      fields: rec.fields.map(f => ({ ...f })),
      unsupportedFields: [...rec.unsupportedFields],
      teamsFormMode: rec.teamsFormMode,
      ...(rec.decidedBy ? { decidedBy: { ...rec.decidedBy } } : {}),
      teamsCardStatus: rec.teamsCardStatus,
      ...(rec.outcomeMessage ? { outcomeMessage: rec.outcomeMessage } : {}),
    };
  }

  private settleWaiters(rec: PendingNativeElicitationRecord, result: ElicitationHandlerResult = { action: 'cancel' }): void {
    const waiters = rec.waiters.splice(0, rec.waiters.length);
    for (const resolve of waiters) {
      try {
        resolve(result);
      } catch { /* ignore */ }
    }
  }

  private pruneExpired(): void {
    const cutoff = this.now() - RECENT_RESOLVED_TTL_MS;
    for (const [key, rec] of this.records) {
      if (rec.state !== 'pending' && rec.state !== 'deciding' && rec.resolvedAtMs !== undefined && rec.resolvedAtMs < cutoff) {
        this.records.delete(key);
      }
    }
    for (const [key, entry] of this.completedByEpoch) {
      if (entry.atMs < cutoff) {
        this.completedByEpoch.delete(key);
      }
    }
  }

  private emitChanged(conversationId: string): void {
    this.opts.onChanged?.(conversationId, this.listForConversation(conversationId));
  }

  listForConversation(conversationId: string): NativeElicitationView[] {
    this.pruneExpired();
    const resolvedId = this.opts.resolveConversationId?.(conversationId) ?? conversationId;
    const out: NativeElicitationView[] = [];
    for (const rec of this.records.values()) {
      if (rec.conversationId === conversationId || rec.conversationId === resolvedId) out.push(this.toView(rec));
    }
    return out.sort((a, b) => a.createdAt.localeCompare(b.createdAt));
  }

  async registerPending(input: RegisterPendingElicitationInput): Promise<NativeElicitationView> {
    this.pruneExpired();
    const requestId = input.event.requestId?.trim();
    if (!requestId) throw new Error('Missing elicitation requestId');
    const key = recordKey(input.conversationId, input.sessionId, requestId);
    const epochCompletion = this.completedByEpoch.get(
      completedEpochKey(input.conversationId, input.sessionId, input.sessionEpoch, requestId),
    );
    const existing = this.records.get(key);
    if (epochCompletion && (!existing || existing.sessionEpoch <= input.sessionEpoch)) {
      log.info('ignoring late registration for already-completed elicitation', {
        conversationId: input.conversationId,
        sessionId: input.sessionId,
        sessionEpoch: input.sessionEpoch,
        requestId,
        action: epochCompletion.action ?? 'cancel',
      });
      if (existing) return this.toView(existing);
      const { fields, unsupportedFields } = normalizeElicitationSchema(input.event.requestedSchema);
      const summary = summarizeElicitationRequest(input.event, input.executionIdentity, fields);
      const promptDigest = computePromptDigest({
        botAppId: this.opts.botAppId,
        conversationId: input.conversationId,
        sessionId: input.sessionId,
        requestId,
        source: summary.source,
        message: summary.message,
        executionIdentity: summary.executionIdentity,
        fields,
        unsupportedFields,
      });
      const state: NativeElicitationState = epochCompletion.action === 'accept'
        ? 'accepted'
        : epochCompletion.action === 'decline'
          ? 'declined'
          : 'cancelled';
      return {
        botAppId: this.opts.botAppId,
        conversationId: input.conversationId,
        isTestChat: input.isTestChat,
        sessionId: input.sessionId,
        requestId,
        promptDigest,
        createdAt: new Date(this.now()).toISOString(),
        state,
        summary,
        fields,
        unsupportedFields,
        teamsFormMode: determineTeamsFormMode(fields, unsupportedFields),
        teamsCardStatus: 'not-applicable',
        outcomeMessage: 'Already completed before registration.',
      };
    }
    if (existing) {
      // Allow a resumed session in a newer epoch to re-register a request that was
      // locally cancelled/expired during an earlier disconnect/replacement.
      if (existing.sessionEpoch < input.sessionEpoch && (existing.state === 'cancelled' || existing.state === 'expired')) {
        this.records.delete(key);
      } else {
        const displayName = cleanText(input.event.elicitationSourceDisplayName, 160);
        if (displayName && existing.summary.sourceDisplayName !== displayName && existing.state === 'pending') {
          existing.summary.sourceDisplayName = displayName;
          this.emitChanged(input.conversationId);
        }
        return this.toView(existing);
      }
    }

    const { fields, unsupportedFields } = normalizeElicitationSchema(input.event.requestedSchema);
    const summary = summarizeElicitationRequest(input.event, input.executionIdentity, fields);
    const teamsFormMode = determineTeamsFormMode(fields, unsupportedFields);
    const promptDigest = computePromptDigest({
      botAppId: this.opts.botAppId,
      conversationId: input.conversationId,
      sessionId: input.sessionId,
      requestId,
      source: summary.source,
      message: summary.message,
      executionIdentity: summary.executionIdentity,
      fields,
      unsupportedFields,
    });

    const record: PendingNativeElicitationRecord = {
      botAppId: this.opts.botAppId,
      conversationId: input.conversationId,
      isTestChat: input.isTestChat,
      sessionId: input.sessionId,
      sessionEpoch: input.sessionEpoch,
      requestId,
      promptDigest,
      createdAt: new Date(this.now()).toISOString(),
      state: 'pending',
      summary,
      fields,
      unsupportedFields,
      teamsFormMode,
      teamsCardStatus: input.isTestChat ? 'not-applicable' : 'unavailable',
      submitDecision: input.submitDecision,
      isSessionActive: input.isSessionActive,
      waiters: [],
    };
    this.records.set(key, record);

    log.info('native elicitation request registered', {
      botAppId: this.opts.botAppId,
      conversationId: input.conversationId,
      isTestChat: input.isTestChat,
      sessionId: input.sessionId,
      requestId,
      source: summary.source,
      fieldCount: fields.length,
      unsupportedFieldCount: unsupportedFields.length,
      teamsFormMode,
      promptDigest,
    });

    this.emitChanged(input.conversationId);

    if (!input.isTestChat && this.opts.teams) {
      try {
        const card = nativeElicitationCard(this.toView(record));
        const sent = await this.opts.teams.sendCard({
          conversationId: input.conversationId,
          card,
        });
        if (sent.delivery) {
          record.teamsCard = sent.delivery;
          record.teamsCardStatus = 'sent';
          log.info('owner-private elicitation card delivered', {
            conversationId: input.conversationId,
            sessionId: input.sessionId,
            requestId,
            messageId: sent.delivery.messageId,
          });
          if (record.state !== 'pending') {
            await this.updateTeamsCardBestEffort(record);
          }
        } else {
          record.teamsCardStatus = 'unavailable';
          log.warn('owner-private elicitation card unavailable; Console remains active', {
            conversationId: input.conversationId,
            sessionId: input.sessionId,
            requestId,
            reason: sent.unavailableReason ?? 'unavailable',
          });
        }
      } catch (err) {
        record.teamsCardStatus = 'unavailable';
        log.warn('owner-private elicitation card send failed; Console remains active', {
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

  /**
   * Wait until the registered elicitation settles (via human submission, SDK
   * completion event, or session cleanup). Always resolves (never rejects) so
   * the SDK handler never leaks an unhandled promise.
   */
  waitForSettlement(conversationId: string, sessionId: string, requestId: string): Promise<ElicitationHandlerResult> {
    const record = this.records.get(recordKey(conversationId, sessionId, requestId));
    if (!record || (record.state !== 'pending' && record.state !== 'deciding')) {
      return Promise.resolve({ action: 'cancel' });
    }
    return new Promise<ElicitationHandlerResult>((resolve) => {
      record.waiters.push(resolve);
    });
  }

  async submitDecision(input: SubmitNativeElicitationDecisionInput): Promise<NativeElicitationDecisionOutcome> {
    this.pruneExpired();
    if (input.action !== 'accept' && input.action !== 'decline' && input.action !== 'cancel') {
      return {
        ok: false,
        code: 'INVALID_ACTION',
        message: 'Action must be accept, decline, or cancel.',
      };
    }
    if (input.botAppId.toLowerCase() !== this.opts.botAppId.toLowerCase()) {
      log.warn('native elicitation decision rejected: bot mismatch', {
        expectedBot: this.opts.botAppId,
        actualBot: input.botAppId,
        requestId: input.requestId,
        surface: input.surface,
      });
      return { ok: false, code: 'BOT_MISMATCH', message: 'Elicitation request belongs to a different bot.' };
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
      log.info('native elicitation decision rejected: unknown or stale request', {
        conversationId: input.conversationId,
        sessionId: input.sessionId,
        requestId: input.requestId,
        surface: input.surface,
      });
      return { ok: false, code: 'NOT_FOUND', message: 'Pending elicitation request was not found or has expired.' };
    }
    if (input.matchesConversation && !input.matchesConversation(record.conversationId)) {
      log.warn('native elicitation decision rejected: conversation mismatch', {
        payloadConversationId: input.conversationId,
        recordConversationId: record.conversationId,
        sessionId: record.sessionId,
        requestId: record.requestId,
        surface: input.surface,
      });
      return { ok: false, code: 'CONVERSATION_MISMATCH', message: 'Elicitation request belongs to a different conversation.' };
    }
    if (record.promptDigest !== input.promptDigest) {
      log.warn('native elicitation decision rejected: digest mismatch', {
        conversationId: record.conversationId,
        sessionId: record.sessionId,
        requestId: record.requestId,
        surface: input.surface,
      });
      return {
        ok: false,
        code: 'DIGEST_MISMATCH',
        message: 'Prompt details no longer match the pending request.',
        view: this.toView(record),
      };
    }
    if (input.surface === 'teams') {
      if (!record.teamsCard || !input.replyToId || input.replyToId.trim() !== record.teamsCard.messageId) {
        log.warn('native elicitation Teams card decision rejected: card message mismatch', {
          conversationId: record.conversationId,
          sessionId: record.sessionId,
          requestId: record.requestId,
          hasCard: !!record.teamsCard,
        });
        return {
          ok: false,
          code: 'CARD_MISMATCH',
          message: 'Card action does not match the active owner-private elicitation card.',
          view: this.toView(record),
        };
      }
    }
    if (record.state !== 'pending') {
      log.info('native elicitation decision rejected: already decided or closed', {
        conversationId: record.conversationId,
        sessionId: record.sessionId,
        requestId: record.requestId,
        state: record.state,
        surface: input.surface,
      });
      return {
        ok: false,
        code: 'ALREADY_DECIDED',
        message: `Elicitation request is already ${record.state}.`,
        view: this.toView(record),
      };
    }
    if (!record.isSessionActive()) {
      record.state = 'expired';
      record.outcomeMessage = 'Session is no longer active; response was not submitted.';
      record.resolvedAtMs = this.now();
      this.settleWaiters(record);
      await this.updateTeamsCardBestEffort(record);
      this.emitChanged(record.conversationId);
      return {
        ok: false,
        code: 'SESSION_INACTIVE',
        message: 'The owning session is no longer active.',
        view: this.toView(record),
      };
    }

    let validatedContent: Record<string, ElicitationFieldValue> | undefined;
    if (input.action === 'accept') {
      let rawContent: Record<string, unknown> | undefined = input.content;
      if (input.surface === 'teams') {
        if (input.teamsPreset) {
          rawContent = { [input.teamsPreset.field]: input.teamsPreset.value };
        } else {
          const mapped: Record<string, unknown> = {};
          const indexed = input.teamsIndexedInputs ?? {};
          for (const [key, val] of Object.entries(indexed)) {
            const idx = Number.parseInt(key.slice(2), 10);
            const field = Number.isInteger(idx) ? record.fields[idx] : undefined;
            if (!field) {
              return { ok: false, code: 'INVALID_CONTENT', message: `Unknown card input "${key}".`, view: this.toView(record) };
            }
            if (field.kind === 'enum') {
              if (val === '' || val === undefined || val === null) continue;
              if (typeof val !== 'string') {
                return { ok: false, code: 'INVALID_CONTENT', message: `Field "${field.title}" must be a choice token.`, view: this.toView(record) };
              }
              const optIdx = decodeTeamsChoiceIndex(val, field.options.length);
              if (optIdx === null) {
                return { ok: false, code: 'INVALID_CONTENT', message: `Field "${field.title}" has an invalid choice.`, view: this.toView(record) };
              }
              mapped[field.name] = field.options[optIdx].value;
            } else if (field.kind === 'multi-select') {
              if (val === '' || val === undefined || val === null) {
                mapped[field.name] = [];
                continue;
              }
              if (typeof val !== 'string') {
                return { ok: false, code: 'INVALID_CONTENT', message: `Field "${field.title}" must be a choice token list.`, view: this.toView(record) };
              }
              const tokens = val.split(',').map(s => s.trim()).filter(Boolean);
              const decoded: string[] = [];
              for (const token of tokens) {
                const optIdx = decodeTeamsChoiceIndex(token, field.options.length);
                if (optIdx === null) {
                  return { ok: false, code: 'INVALID_CONTENT', message: `Field "${field.title}" contains an invalid selection.`, view: this.toView(record) };
                }
                decoded.push(field.options[optIdx].value);
              }
              mapped[field.name] = decoded;
            } else {
              mapped[field.name] = val;
            }
          }
          rawContent = mapped;
        }
      }
      const checked = validateElicitationContent(record.fields, record.unsupportedFields, rawContent, input.surface);
      if (!checked.ok) {
        return {
          ok: false,
          code: 'INVALID_CONTENT',
          message: checked.message,
          view: this.toView(record),
        };
      }
      validatedContent = checked.content;
    }

    // Single-winner lock before awaiting SDK RPC.
    record.state = 'deciding';
    this.emitChanged(record.conversationId);

    const action: NativeElicitationAction = input.action;
    const rpcParams: ElicitationDecisionRequest = {
      requestId: record.requestId,
      result: {
        action,
        ...(action === 'accept' && validatedContent ? { content: validatedContent } : {}),
      },
      decisionContext: {
        outcome: 'prompted_user',
        source: 'human_response',
        surface: 'sdk',
        responseCapability: 'interactive',
      },
    };

    try {
      const rpcResult = await record.submitDecision(rpcParams);
      const applied = !!rpcResult && typeof rpcResult === 'object'
        && (rpcResult as { success?: unknown }).success === true;
      if (!applied) {
        if (record.state === 'deciding') {
          record.state = 'expired';
          record.outcomeMessage = 'Request was already resolved before this response arrived.';
          record.resolvedAtMs = this.now();
        }
        this.settleWaiters(record);
        log.info('native elicitation decision not applied by SDK (already resolved)', {
          botAppId: record.botAppId,
          conversationId: record.conversationId,
          sessionId: record.sessionId,
          requestId: record.requestId,
          surface: input.surface,
          action,
        });
        await this.updateTeamsCardBestEffort(record);
        this.emitChanged(record.conversationId);
        return {
          ok: false,
          code: 'ALREADY_RESOLVED',
          message: 'The elicitation request was already resolved.',
          view: this.toView(record),
        };
      }

      const finalState: 'accepted' | 'declined' | 'cancelled' =
        action === 'accept' ? 'accepted' : action === 'decline' ? 'declined' : 'cancelled';
      record.state = finalState;
      record.decidedBy = {
        surface: input.surface,
        principal: input.principal,
        decidedAt: new Date(this.now()).toISOString(),
      };
      record.outcomeMessage = finalState === 'accepted'
        ? 'Submitted by owner.'
        : finalState === 'declined'
          ? 'Declined by owner.'
          : 'Cancelled by owner.';
      record.resolvedAtMs = this.now();
      this.settleWaiters(record);

      log.info('native elicitation decision applied', {
        botAppId: record.botAppId,
        conversationId: record.conversationId,
        sessionId: record.sessionId,
        requestId: record.requestId,
        promptDigest: record.promptDigest,
        surface: input.surface,
        principal: input.principal,
        action,
        finalState,
      });

      await this.updateTeamsCardBestEffort(record);
      this.emitChanged(record.conversationId);
      return { ok: true, state: finalState, view: this.toView(record) };
    } catch (err) {
      const msg = err instanceof Error ? err.message : String(err);
      if (record.state === 'deciding') {
        record.state = 'expired';
        record.outcomeMessage = `Response could not be delivered (${cleanText(msg, 120)}).`;
        record.resolvedAtMs = this.now();
      }
      this.settleWaiters(record);
      log.warn('native elicitation decision RPC failed', {
        botAppId: record.botAppId,
        conversationId: record.conversationId,
        sessionId: record.sessionId,
        requestId: record.requestId,
        surface: input.surface,
        action,
        error: msg,
      });
      await this.updateTeamsCardBestEffort(record);
      this.emitChanged(record.conversationId);
      return {
        ok: false,
        code: 'RPC_FAILED',
        message: 'Could not deliver response to Copilot session; request was not accepted.',
        view: this.toView(record),
      };
    }
  }

  async completeFromSdk(
    conversationId: string,
    sessionId: string,
    event: Pick<ElicitationCompletedData, 'requestId' | 'action'>,
    sessionEpoch?: number,
  ): Promise<void> {
    const requestId = event.requestId?.trim();
    if (!requestId) return;
    if (sessionEpoch !== undefined) {
      this.completedByEpoch.set(
        completedEpochKey(conversationId, sessionId, sessionEpoch, requestId),
        { action: event.action, atMs: this.now() },
      );
    }
    const record = this.records.get(recordKey(conversationId, sessionId, requestId));
    if (!record) return;
    if (sessionEpoch !== undefined && record.sessionEpoch !== sessionEpoch) return;
    if (record.state === 'accepted' || record.state === 'declined' || record.state === 'cancelled' || record.state === 'expired') {
      this.settleWaiters(record);
      return;
    }

    if (event.action === 'accept') {
      record.state = 'accepted';
      record.outcomeMessage = record.outcomeMessage ?? 'Completed (accepted).';
    } else if (event.action === 'decline') {
      record.state = 'declined';
      record.outcomeMessage = record.outcomeMessage ?? 'Completed (declined).';
    } else {
      record.state = 'cancelled';
      record.outcomeMessage = 'Cancelled before completion.';
    }
    record.resolvedAtMs = this.now();
    this.settleWaiters(record);

    log.info('native elicitation completed via SDK event', {
      conversationId,
      sessionId,
      requestId,
      action: event.action ?? 'cancel',
      state: record.state,
    });

    await this.updateTeamsCardBestEffort(record);
    this.emitChanged(conversationId);
  }

  hasPendingForConversation(conversationId: string): boolean {
    for (const rec of this.records.values()) {
      if (rec.conversationId !== conversationId) continue;
      if (rec.state === 'pending' || rec.state === 'deciding') return true;
    }
    return false;
  }

  async clearSession(
    conversationId: string,
    sessionId?: string,
    reason = 'Session ended before a response was submitted.',
    sessionEpoch?: number,
  ): Promise<void> {
    const updated: PendingNativeElicitationRecord[] = [];
    for (const rec of this.records.values()) {
      if (rec.conversationId !== conversationId) continue;
      if (sessionId && rec.sessionId !== sessionId) continue;
      if (sessionEpoch !== undefined && rec.sessionEpoch !== sessionEpoch) continue;
      if (rec.state === 'pending' || rec.state === 'deciding') {
        rec.state = 'cancelled';
        rec.outcomeMessage = reason;
        rec.resolvedAtMs = this.now();
        this.settleWaiters(rec);
        updated.push(rec);
      }
    }
    if (updated.length === 0) return;
    await Promise.allSettled(updated.map(rec => this.updateTeamsCardBestEffort(rec)));
    this.emitChanged(conversationId);
  }

  private async updateTeamsCardBestEffort(record: PendingNativeElicitationRecord): Promise<void> {
    if (!record.teamsCard || !this.opts.teams) return;
    try {
      await this.opts.teams.updateCard({
        delivery: record.teamsCard,
        card: nativeElicitationCard(this.toView(record)),
      });
    } catch (err) {
      log.warn('owner-private elicitation card update failed', {
        conversationId: record.conversationId,
        requestId: record.requestId,
        error: err instanceof Error ? err.message : String(err),
      });
    }
  }
}

export function extractElicitationContextRequest(context: ElicitationContext): RegisterPendingElicitationInput['event'] | null {
  const requestId = context.requestId?.trim();
  if (!requestId) return null;
  return {
    requestId,
    message: context.message,
    mode: context.mode,
    elicitationSource: context.elicitationSource,
    requestedSchema: context.requestedSchema,
    url: context.url,
  };
}
