// Copyright (c) Microsoft Corporation.
// Licensed under the MIT License.

import { AAD_OBJECT_ID_PATTERN } from './repo/global-users.js';

export interface WorkingHoursAllowedPerson {
  tenantId: string;
  aadId: string;
  label?: string;
}

export interface WorkingHoursAllowedBot {
  botId: string;
  label?: string;
}

export interface WorkingHoursConfig {
  enabled: boolean;
  timeZone: string;
  /** Days of week in 0..6 (0 = Sunday .. 6 = Saturday). */
  days: number[];
  /** Inclusive window start in HH:MM (00:00..23:59). */
  start: string;
  /** Exclusive window end in HH:MM (00:01..24:00), strictly greater than start. */
  end: string;
  allowedPeople: WorkingHoursAllowedPerson[];
  allowedBots: WorkingHoursAllowedBot[];
}

export type WorkingHoursOverride = Partial<WorkingHoursConfig>;

export interface ResolvedWorkingHoursConfig {
  config: WorkingHoursConfig;
  /** Set when an enabled override failed validation. Evaluation fails closed
   *  (window treated as closed, no allowlist bypass) instead of falling back
   *  to answering around the clock. */
  invalidError?: string;
}

export interface WorkingHoursSubject {
  source: string;
  ownerAadId?: string;
  botTenantId?: string;
  tenantId?: string;
  actorAadId?: string;
  actorBotId?: string;
  actorBotOwnerOid?: string;
}

export const DEFAULT_WORKING_HOURS: WorkingHoursConfig = {
  enabled: false,
  timeZone: 'UTC',
  days: [1, 2, 3, 4, 5],
  start: '09:00',
  end: '18:00',
  allowedPeople: [],
  allowedBots: [],
};

const WEEKDAY_TO_INDEX: Readonly<Record<string, number>> = {
  Sun: 0,
  Mon: 1,
  Tue: 2,
  Wed: 3,
  Thu: 4,
  Fri: 5,
  Sat: 6,
};

let cachedTimeZones: ReadonlySet<string> | null = null;

function supportedIanaTimeZones(): ReadonlySet<string> {
  if (!cachedTimeZones) {
    const zones = new Set<string>(['UTC', 'Etc/UTC']);
    const supportedValuesOf = (Intl as { supportedValuesOf?: (key: string) => string[] }).supportedValuesOf;
    if (typeof supportedValuesOf === 'function') {
      for (const z of supportedValuesOf('timeZone')) zones.add(z);
    }
    cachedTimeZones = zones;
  }
  return cachedTimeZones;
}

export function isValidIanaTimeZone(value: unknown): value is string {
  if (typeof value !== 'string') return false;
  const trimmed = value.trim();
  if (!trimmed || trimmed !== value) return false;
  // Reject fixed numeric offsets like "+08:00" or "GMT+8" — require an IANA zone.
  if (/^(?:GMT|UTC)?[+-]\d/i.test(trimmed)) return false;
  try {
    const dtf = new Intl.DateTimeFormat('en-US', { timeZone: trimmed });
    const resolved = dtf.resolvedOptions().timeZone;
    const supported = supportedIanaTimeZones();
    return supported.has(trimmed) || supported.has(resolved);
  } catch {
    return false;
  }
}

export function parseClockMinutes(value: unknown, allow2400: boolean): number | null {
  if (typeof value !== 'string') return null;
  const m = /^(\d{2}):(\d{2})$/.exec(value);
  if (!m) return null;
  const hours = Number(m[1]);
  const minutes = Number(m[2]);
  if (!Number.isInteger(hours) || !Number.isInteger(minutes)) return null;
  if (hours === 24 && minutes === 0 && allow2400) return 24 * 60;
  if (hours < 0 || hours > 23 || minutes < 0 || minutes > 59) return null;
  return hours * 60 + minutes;
}

function cleanLabel(value: unknown): string | undefined {
  if (value === undefined || value === null) return undefined;
  if (typeof value !== 'string') throw new Error('label must be a string');
  const trimmed = value.trim();
  if (!trimmed) return undefined;
  if (trimmed.length > 120) throw new Error('label must be at most 120 characters');
  return trimmed;
}

function normalizeGuid(value: unknown, field: string): string {
  if (typeof value !== 'string' || !AAD_OBJECT_ID_PATTERN.test(value.trim())) {
    throw new Error(`${field} must be a valid GUID`);
  }
  return value.trim().toLowerCase();
}

export function validateWorkingHoursConfig(raw: unknown): WorkingHoursConfig {
  if (!raw || typeof raw !== 'object' || Array.isArray(raw)) {
    throw new Error('workingHours must be an object');
  }
  const obj = raw as Record<string, unknown>;
  if (typeof obj.enabled !== 'boolean') {
    throw new Error('workingHours.enabled must be a boolean');
  }
  const timeZone = obj.timeZone === undefined ? DEFAULT_WORKING_HOURS.timeZone : obj.timeZone;
  if (!isValidIanaTimeZone(timeZone)) {
    throw new Error('workingHours.timeZone must be a valid IANA timezone');
  }
  const rawDays = obj.days === undefined ? DEFAULT_WORKING_HOURS.days : obj.days;
  if (!Array.isArray(rawDays) || rawDays.length === 0) {
    throw new Error('workingHours.days must be a non-empty array of integers 0-6');
  }
  const daySet = new Set<number>();
  for (const d of rawDays) {
    if (typeof d !== 'number' || !Number.isInteger(d) || d < 0 || d > 6) {
      throw new Error('workingHours.days entries must be integers between 0 and 6');
    }
    daySet.add(d);
  }
  const days = [...daySet].sort((a, b) => a - b);

  const start = obj.start === undefined ? DEFAULT_WORKING_HOURS.start : obj.start;
  const end = obj.end === undefined ? DEFAULT_WORKING_HOURS.end : obj.end;
  const startMin = parseClockMinutes(start, false);
  const endMin = parseClockMinutes(end, true);
  if (startMin === null) throw new Error('workingHours.start must be HH:MM (00:00-23:59)');
  if (endMin === null) throw new Error('workingHours.end must be HH:MM (00:01-24:00)');
  if (startMin >= endMin) throw new Error('workingHours.start must be earlier than workingHours.end');

  const rawPeople = obj.allowedPeople === undefined ? [] : obj.allowedPeople;
  if (!Array.isArray(rawPeople)) throw new Error('workingHours.allowedPeople must be an array');
  const seenPeople = new Set<string>();
  const allowedPeople: WorkingHoursAllowedPerson[] = [];
  for (const item of rawPeople) {
    if (!item || typeof item !== 'object' || Array.isArray(item)) {
      throw new Error('workingHours.allowedPeople entries must be objects');
    }
    const entry = item as Record<string, unknown>;
    const tenantId = normalizeGuid(entry.tenantId, 'allowedPeople.tenantId');
    const aadId = normalizeGuid(entry.aadId, 'allowedPeople.aadId');
    const label = cleanLabel(entry.label);
    const key = `${tenantId}:${aadId}`;
    if (seenPeople.has(key)) continue;
    seenPeople.add(key);
    allowedPeople.push(label ? { tenantId, aadId, label } : { tenantId, aadId });
  }

  const rawBots = obj.allowedBots === undefined ? [] : obj.allowedBots;
  if (!Array.isArray(rawBots)) throw new Error('workingHours.allowedBots must be an array');
  const seenBots = new Set<string>();
  const allowedBots: WorkingHoursAllowedBot[] = [];
  for (const item of rawBots) {
    if (!item || typeof item !== 'object' || Array.isArray(item)) {
      throw new Error('workingHours.allowedBots entries must be objects');
    }
    const entry = item as Record<string, unknown>;
    const botId = normalizeGuid(entry.botId, 'allowedBots.botId');
    const label = cleanLabel(entry.label);
    if (seenBots.has(botId)) continue;
    seenBots.add(botId);
    allowedBots.push(label ? { botId, label } : { botId });
  }

  return {
    enabled: obj.enabled,
    timeZone,
    days,
    start: start as string,
    end: end as string,
    allowedPeople,
    allowedBots,
  };
}

/** Resolve possibly hand-edited config. Missing config is off (original path).
 *  An enabled configuration that is invalid fails closed (treated as enabled
 *  with `invalidError` set) and never falls back to 24/7 answering. */
export function resolveWorkingHoursConfig(override: unknown): ResolvedWorkingHoursConfig {
  if (override === undefined || override === null) {
    return { config: { ...DEFAULT_WORKING_HOURS, days: [...DEFAULT_WORKING_HOURS.days], allowedPeople: [], allowedBots: [] } };
  }
  if (typeof override !== 'object' || Array.isArray(override)) {
    return {
      config: { ...DEFAULT_WORKING_HOURS, enabled: true, days: [...DEFAULT_WORKING_HOURS.days], allowedPeople: [], allowedBots: [] },
      invalidError: 'workingHours must be an object',
    };
  }
  const obj = override as Record<string, unknown>;
  if (obj.enabled === false) {
    try {
      return { config: validateWorkingHoursConfig(obj) };
    } catch {
      return { config: { ...DEFAULT_WORKING_HOURS, enabled: false, days: [...DEFAULT_WORKING_HOURS.days], allowedPeople: [], allowedBots: [] } };
    }
  }
  try {
    return { config: validateWorkingHoursConfig(obj) };
  } catch (err) {
    return {
      config: { ...DEFAULT_WORKING_HOURS, enabled: true, days: [...DEFAULT_WORKING_HOURS.days], allowedPeople: [], allowedBots: [] },
      invalidError: err instanceof Error ? err.message : String(err),
    };
  }
}

export function isWithinWorkingHours(resolved: ResolvedWorkingHoursConfig, nowMs = Date.now()): boolean {
  if (!resolved.config.enabled) return true;
  if (resolved.invalidError) return false;
  const startMin = parseClockMinutes(resolved.config.start, false);
  const endMin = parseClockMinutes(resolved.config.end, true);
  if (startMin === null || endMin === null || startMin >= endMin) return false;
  let parts: Intl.DateTimeFormatPart[];
  try {
    parts = new Intl.DateTimeFormat('en-US', {
      timeZone: resolved.config.timeZone,
      weekday: 'short',
      hour: '2-digit',
      minute: '2-digit',
      hourCycle: 'h23',
    }).formatToParts(new Date(nowMs));
  } catch {
    return false;
  }
  const weekday = parts.find(p => p.type === 'weekday')?.value;
  const hourStr = parts.find(p => p.type === 'hour')?.value;
  const minuteStr = parts.find(p => p.type === 'minute')?.value;
  const dayIndex = weekday ? WEEKDAY_TO_INDEX[weekday] : undefined;
  if (dayIndex === undefined || !hourStr || !minuteStr) return false;
  const hour = Number(hourStr) === 24 ? 0 : Number(hourStr);
  const minute = Number(minuteStr);
  if (!Number.isInteger(hour) || !Number.isInteger(minute)) return false;
  if (!resolved.config.days.includes(dayIndex)) return false;
  const minutes = hour * 60 + minute;
  return minutes >= startMin && minutes < endMin;
}

/** True when a sender is exempt from working-hours gating (always-on). */
export function isWorkingHoursExempt(
  resolved: ResolvedWorkingHoursConfig,
  subject: WorkingHoursSubject,
): boolean {
  if (!resolved.config.enabled) return true;
  // Only live Teams human requests and bot-to-bot Peer requests are gated.
  if (subject.source !== 'teams' && subject.source !== 'bot') return true;

  const ownerAad = subject.ownerAadId?.trim().toLowerCase();
  const botTenant = subject.botTenantId?.trim().toLowerCase();
  const actorAad = subject.actorAadId?.trim();
  const actorBot = subject.actorBotId?.trim();
  const tenant = subject.tenantId?.trim().toLowerCase();

  // The bot's own human owner is always allowed to reach their bot.
  if (
    subject.source === 'teams'
    && !actorBot
    && actorAad
    && AAD_OBJECT_ID_PATTERN.test(actorAad)
    && ownerAad
    && actorAad.toLowerCase() === ownerAad
    && (!botTenant || !tenant || tenant === botTenant)
  ) {
    return true;
  }

  // Fail closed on invalid enabled configuration: no allowlist bypass.
  if (resolved.invalidError) return false;

  if (subject.source === 'teams') {
    if (!tenant || !AAD_OBJECT_ID_PATTERN.test(tenant)) return false;
    if (!actorAad || !AAD_OBJECT_ID_PATTERN.test(actorAad)) return false;
    const aadLower = actorAad.toLowerCase();
    return resolved.config.allowedPeople.some(
      p => p.tenantId === tenant && p.aadId === aadLower,
    );
  }

  // source === 'bot': named bot OR bot owned by an allowlisted person (via
  // trusted server-side actorBotOwnerOid from #553/#598). Missing/unknown
  // owner never grants an exemption.
  if (actorBot && AAD_OBJECT_ID_PATTERN.test(actorBot)) {
    const botLower = actorBot.toLowerCase();
    if (resolved.config.allowedBots.some(b => b.botId === botLower)) {
      return true;
    }
  }
  const ownerOid = subject.actorBotOwnerOid?.trim();
  const effectiveTenant = tenant ?? botTenant;
  if (
    ownerOid
    && AAD_OBJECT_ID_PATTERN.test(ownerOid)
    && effectiveTenant
    && AAD_OBJECT_ID_PATTERN.test(effectiveTenant)
  ) {
    const ownerLower = ownerOid.toLowerCase();
    return resolved.config.allowedPeople.some(
      p => p.tenantId === effectiveTenant && p.aadId === ownerLower,
    );
  }
  return false;
}

export function shouldHoldForWorkingHours(
  resolved: ResolvedWorkingHoursConfig,
  subject: WorkingHoursSubject,
  nowMs = Date.now(),
): boolean {
  if (!resolved.config.enabled) return false;
  if (isWorkingHoursExempt(resolved, subject)) return false;
  return !isWithinWorkingHours(resolved, nowMs);
}

export function workingHoursSenderKey(subject: {
  source: string;
  tenantId?: string;
  actorAadId?: string;
  actorBotId?: string;
  conversationId?: string;
}): string {
  if (subject.source === 'bot' && subject.actorBotId && AAD_OBJECT_ID_PATTERN.test(subject.actorBotId.trim())) {
    return `bot:${subject.actorBotId.trim().toLowerCase()}`;
  }
  if (subject.actorAadId && AAD_OBJECT_ID_PATTERN.test(subject.actorAadId.trim())) {
    const tenant = subject.tenantId?.trim().toLowerCase() || 'unknown';
    return `human:${tenant}:${subject.actorAadId.trim().toLowerCase()}`;
  }
  return `unknown:${subject.source}:${subject.conversationId ?? 'none'}`;
}

export function formatClockInTimeZone(tsMs: number, timeZone: string): string {
  try {
    const parts = new Intl.DateTimeFormat('en-US', {
      timeZone,
      hour: '2-digit',
      minute: '2-digit',
      hourCycle: 'h23',
    }).formatToParts(new Date(tsMs));
    const hour = parts.find(p => p.type === 'hour')?.value ?? '00';
    const minute = parts.find(p => p.type === 'minute')?.value ?? '00';
    return `${hour === '24' ? '00' : hour}:${minute}`;
  } catch {
    return new Date(tsMs).toISOString().slice(11, 16);
  }
}

export function formatWorkingHoursArrivalNotice(input: {
  oldestCreatedAtMs: number;
  nowMs: number;
  timeZone: string;
  itemCount: number;
  droppedCount: number;
}): string {
  const arrivedAt = formatClockInTimeZone(input.oldestCreatedAtMs, input.timeZone);
  const ageDays = Math.floor(Math.max(0, input.nowMs - input.oldestCreatedAtMs) / 86_400_000);
  const ageSuffix = ageDays >= 1 ? ` (this is ${ageDays} ${ageDays === 1 ? 'day' : 'days'} old)` : '';
  const lead = input.itemCount > 1
    ? `Your messages arrived starting at ${arrivedAt}${ageSuffix} and were queued until the response window opened.`
    : `Your message arrived at ${arrivedAt}${ageSuffix} and was queued until the response window opened.`;
  if (input.droppedCount > 0) {
    return `${lead} ${input.droppedCount} earlier ${input.droppedCount === 1 ? 'message was' : 'messages were'} dropped due to queue limits.`;
  }
  return lead;
}

/** Recursively strip attachmentToken fields before persisting any queued payload. */
export function stripAttachmentTokens<T>(value: T): T {
  if (Array.isArray(value)) return value.map(stripAttachmentTokens) as unknown as T;
  if (value && typeof value === 'object') {
    const out: Record<string, unknown> = {};
    for (const [k, v] of Object.entries(value as Record<string, unknown>)) {
      if (k === 'attachmentToken' || k === 'attachment_token') continue;
      out[k] = stripAttachmentTokens(v);
    }
    return out as T;
  }
  return value;
}
